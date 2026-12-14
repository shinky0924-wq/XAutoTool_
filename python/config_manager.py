"""
Excel設定ファイル管理 (openpyxl)
- Windows環境での PermissionError (Excelが開かれている場合) 対策
  -> 一時ファイルへのコピー読み取り & 再試行リトライ機構
- 「アカウント情報.xlsx」と「アカウント名情報.xlsx」の読み書き
"""

import os
import sys
import re
import copy
import shutil
import tempfile
import time
import json
import zipfile
import stat
import socket
import platform
import getpass
import hashlib
from datetime import datetime
import openpyxl

# Windows CP932 / Emoji UnicodeEncodeError 対策
if sys.platform == "win32":
    try:
        if sys.stdout is not None:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if sys.stderr is not None:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

def normalize_screen_name(val: str) -> str:
    """
    URLや@が含まれていても、純粋なX(Twitter)スクリーン名（ユーザーID）のみを完全抽出
    対応例:
    - "https://x.com/elonmusk" -> "elonmusk"
    - "https://x.com/https://x.com/elonmusk" -> "elonmusk"
    - "@https://x.com/elonmusk" -> "elonmusk"
    - "https://x.com/@elonmusk" -> "elonmusk"
    - "https://twitter.com/elonmusk/" -> "elonmusk"
    - "https://x.com/elonmusk/status/12345678" -> "elonmusk"
    - "https://x.com/elonmusk?s=20" -> "elonmusk"
    - "@elonmusk" -> "elonmusk"
    - "elonmusk" -> "elonmusk"
    """
    if not val:
        return ""
    s = str(val).strip().lstrip("@").strip()
    while True:
        m = re.match(r'^(?:https?://)?(?:www.)?(?:x|twitter).com/+@?', s, re.IGNORECASE)
        if m:
            s = s[m.end():].strip().lstrip("@").strip()
            continue
        if s.startswith("@"):
            s = s.lstrip("@").strip()
            continue
        if "x.com/" in s.lower() or "twitter.com/" in s.lower():
            parts = re.split(r'(?:https?://)?(?:www.)?(?:x|twitter).com/+@?', s, flags=re.IGNORECASE)
            s = parts[-1].strip().lstrip("@").strip()
            continue
        break

    s = s.split("?")[0].split("#")[0].rstrip("/")
    if "/" in s:
        s = s.split("/")[0]
    return s.lstrip("@").strip()


def is_placeholder_target(val: str) -> bool:
    """テンプレート初期サンプル (@sample_user_01 等) のダミーアカウントを判定して実行除外する"""
    clean = normalize_screen_name(val).lower()
    if not clean:
        return True
    return bool(re.match(r'^(?:sample_user|sample_account|dummy_user|example_user|test_user)(?:_\d+|\d+)?$', clean))


_FULLWIDTH_TRANS = str.maketrans("０１２３４５６７８９：；〜～−‐—－、／．", "0123456789:;------,/.")


def parse_active_hours_spec(spec: str) -> list[tuple[int, int]]:
    """
    稼働時間帯文字列 (例: "09:00-17:00", "22:00-04:00", "07:00-10:00, 19:00-23:00", "9時-18時")
    を (開始分, 終了分) のタプルリスト (0〜1440分) にパース。
    空欄 / "24時間" / "常時" 等の場合は空リスト []（＝24時間常に稼働）を返す。
    """
    raw = str(spec or "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return []
    low = raw.replace(" ", "").replace("　", "").lower()
    if low in ("24", "24h", "24時間", "常時", "いつでも", "終日", "all", "always", "なし", "未設定", "-"):
        return []

    parts = [p.strip() for p in re.split(r"[,;/\n]+", raw) if p.strip()]
    windows: list[tuple[int, int]] = []
    time_pat = re.compile(
        r"(\d{1,2})(?::(\d{1,2})|時(\d{1,2})?分?)?\s*(?:-|to)\s*(\d{1,2})(?::(\d{1,2})|時(\d{1,2})?分?)?",
        re.IGNORECASE,
    )
    for part in parts:
        p_norm = part.replace("〜", "-").replace("~", "-").replace("から", "-")
        m = time_pat.search(p_norm)
        if not m:
            continue
        try:
            sh = int(m.group(1))
            sm = int(m.group(2) or m.group(3) or 0)
            eh = int(m.group(4))
            em = int(m.group(5) or m.group(6) or 0)
            if not (0 <= sh <= 24 and 0 <= sm < 60 and 0 <= eh <= 24 and 0 <= em < 60):
                continue
            start_min = min(1440, sh * 60 + sm)
            end_min = min(1440, eh * 60 + em)
            if start_min == end_min or (start_min == 0 and end_min == 1440):
                # 00:00-24:00 または 同一時刻は24時間扱い
                return []
            windows.append((start_min, end_min))
        except Exception:
            continue
    return windows


def is_within_active_hours(spec: str, now_dt: datetime = None) -> tuple[bool, int]:
    """
    現在時刻が稼働時間帯内かどうか判定する。
    戻り値: (is_active: bool, seconds_until_next_start: int)
    """
    windows = parse_active_hours_spec(spec)
    if not windows:
        return True, 0

    now = now_dt or datetime.now()
    cur_sec = now.hour * 3600 + now.minute * 60 + now.second
    cur_min = now.hour * 60 + now.minute

    for start_min, end_min in windows:
        if start_min < end_min:
            if start_min <= cur_min < end_min:
                return True, 0
        else:
            # 日跨ぎウィンドウ (例: 22:00-04:00)
            if cur_min >= start_min or cur_min < end_min:
                return True, 0

    # 時間外: 次に開始するウィンドウまでの最短秒数を計算
    min_wait = 86400
    for start_min, _ in windows:
        start_sec = start_min * 60
        diff = start_sec - cur_sec
        if diff <= 0:
            diff += 86400
        if diff < min_wait:
            min_wait = diff
    return False, max(1, int(min_wait))


def normalize_time_unit(unit_val: str, default_unit: str = "分") -> str:
    """時間単位文字列を '秒' | '分' | '時間' に正規化"""
    u = str(unit_val or "").strip().lower()
    if any(k in u for k in ("秒", "sec")) or u == "s":
        return "秒"
    if any(k in u for k in ("時", "hour", "hr")) or u == "h":
        return "時間"
    if any(k in u for k in ("分", "min")) or u == "m":
        return "分"
    du = str(default_unit or "分").strip().lower()
    if any(k in du for k in ("秒", "sec")) or du == "s":
        return "秒"
    if any(k in du for k in ("時", "hour", "hr")) or du == "h":
        return "時間"
    return "分"


def parse_delay_to_seconds(val_str, default_unit: str = "分") -> float:
    """
    遅延時間文字列（例: '60', '60分', '1.5時間', '30秒', '90m', '2h', '45s'）を秒数へ変換。
    数値に単位が明記されている場合はその単位を優先し、数値のみの場合は default_unit を適用する。
    """
    raw = str(val_str if val_str is not None else "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return 0.0
    m = re.search(r'(\d+(?:\.\d+)?)', raw)
    if not m:
        return 0.0
    try:
        num = float(m.group(1))
    except Exception:
        return 0.0
    low = raw.lower()
    if re.search(r'(?:秒|sec|s)\b', low) or "秒" in low:
        mult = 1.0
    elif re.search(r'(?:時間|時|hour|hrs|hr|h)\b', low) or "時間" in low or "時" in low:
        mult = 3600.0
    elif re.search(r'(?:分|min|mins|m)\b', low) or "分" in low:
        mult = 60.0
    else:
        norm_u = normalize_time_unit(default_unit, "分")
        mult = 1.0 if norm_u == "秒" else (3600.0 if norm_u == "時間" else 60.0)
    return max(0.0, num * mult)


def _default_auto_delete_settings() -> dict:
    return {
        "follow": {"enabled": False, "min_delay": 60.0, "max_delay": 180.0, "unit": "分", "min_seconds": 3600.0, "max_seconds": 10800.0, "max_per_run": 10},
        "like": {"enabled": False, "min_delay": 60.0, "max_delay": 180.0, "unit": "分", "min_seconds": 3600.0, "max_seconds": 10800.0, "max_per_run": 10},
        "reply": {"enabled": False, "min_delay": 120.0, "max_delay": 360.0, "unit": "分", "min_seconds": 7200.0, "max_seconds": 21600.0, "max_per_run": 10},
        "quote": {"enabled": False, "min_delay": 120.0, "max_delay": 360.0, "unit": "分", "min_seconds": 7200.0, "max_seconds": 21600.0, "max_per_run": 10},
    }


def _default_target_filter_settings() -> dict:
    return {
        "mode": "off",
        "target_condition": "現在、夜職・風俗・出稼ぎ・移籍などの仕事先や在籍先を探している、または働くことを検討・相談している女性本人のアカウント",
        "exclude_condition": "店舗公式アカウント、出勤・待機・写メ日記の宣伝、在籍紹介・スカウト・求人仲介・紹介業者、男性客・体験談レポ・口コミアカウント、業者Bot、仕事探しと無関係な雑談、女性本人か判断できないアカウント",
        "ng_words": "本日出勤,出勤情報,写メ日記,ご予約,満枠,無料案内所,案内所,在籍嬢,女の子募集,ボーイ募集,スタッフ募集,スカウト,紹介できます,体験談,客レポ,店レポ,風俗レポ,裏垢男子",
        "fetch_profile_and_posts": True,
        "strict_no_fallback": True,
    }


def _default_anti_detection_settings() -> dict:
    return {
        "show_browser": None,        # None=GUI連動 / True=1=ON(表示) / False=0=OFF(非表示)
        "simultaneous_guard": None,  # None=GUI連動 / True=1=ON / False=0=OFF
        "stealth_env_guard": None,   # None=GUI連動 / True=1=ON / False=0=OFF
        "startup_warmup": None,      # None=未指定 / True=1=ON(起動時ウォームアップ) / False=0=OFF
        "wait_warmup": None,         # None=未指定 / True=1=ON(待機中ウォームアップ) / False=0=OFF
        "warmup_mode": "",           # ""=GUI連動 / "always" / "startup_only" / "wait_only" / "migration" / "off"
    }


def _default_ai_output_ng_words() -> list[dict]:
    return [
        {"phrase": "この投稿者に向けて", "enabled": True, "note": "AI作成拒否の定型前置き"},
        {"phrase": "作成することはできません", "enabled": True, "note": "AI作成拒否文"},
        {"phrase": "できかねます", "enabled": True, "note": "AI拒否表現"},
        {"phrase": "成人確認を徹底し", "enabled": True, "note": "AI倫理ガイドライン定型文"},
        {"phrase": "法令順守について事実だけを明示", "enabled": True, "note": "AI倫理ガイドライン定型文"},
        {"phrase": "お応えできません", "enabled": True, "note": "AIリクエスト拒否"},
        {"phrase": "控えさせていただきます", "enabled": True, "note": "AI作成拒否表現"},
        {"phrase": "ポリシーに反する", "enabled": True, "note": "AIポリシー違反警告"},
        {"phrase": "ガイドラインに違反", "enabled": True, "note": "AIガイドライン警告"},
        {"phrase": "I cannot create", "enabled": True, "note": "英語AI作成拒否"},
        {"phrase": "I'm sorry, but", "enabled": True, "note": "英語AI拒否前置き"},
    ]


def _default_skip_behavior_settings() -> dict:
    return {
        "retry_same_ai_enabled": True,       # 生成不可時・同一AI再試行 (True=1=ON / False=0=OFF)
        "retry_same_ai_count": 3,            # 同一AI再試行回数(回)
        "skip_wait_min_minutes": 0.0,        # スキップ時待機時間最小(分)
        "skip_wait_max_minutes": 0.0,        # スキップ時待機時間最大(分)
        "record_db_on_skip": False,          # スキップ時DB登録 (False=0=OFF / True=1=ON)
        "ai_output_ng_check_enabled": True,  # AI出力NG語句チェック (True=1=ON / False=0=OFF)
    }


def _default_safety_guard_settings() -> dict:
    return {
        "rate_limit_immediate_stop": True,    # 制限・HTTP 429検知時・即座停止 (True=1=ON / False=0=OFF)
        "rate_limit_cooldown_hours": 12.0,    # 制限検知時の待機時間 (時間 / 0=当日停止)
        "organic_browsing_enabled": True,     # 人間らしい閲覧・寄り道行動 (True=1=ON / False=0=OFF)
        "duplicate_text_guard_enabled": True, # 送信文面重複チェック・自動変化 (True=1=ON / False=0=OFF)
        "shadowban_check_enabled": True,      # 起動時シャドウバンチェック (True=1=ON / False=0=OFF)
        "shadowban_cooldown_days": 7.0,       # シャドウバン検知時の放置日数 (日 / 既定: 7日)
        "shadowban_appeal_text": (
            "@michaelo\n"
            "　\n"
            "@Safety\n"
            "　\n"
            "@support\n\n"
            "Please review @{account_id} .My posts don't appear in search results, and my replies are hidden. I've deleted all potentially violating content. Please review my account and restore its visibility, including posts, replies, and timeline."
        ),
    }


def _default_incoming_reply_settings(kind: str = "dm") -> dict:
    return {
        "enabled": False,
        "memo": "",
        "ai_gen": False,
        "fixed_daily_max": 0,
        "ai_daily_max": 0,
        "max_per_run": 3,
        "min_interval": 30.0,
        "max_interval": 90.0,
        "like_enabled": False,
        "follow_enabled": False,
        "fixed_text_mode": "sequential",
        "fixed_texts": [],
        "ai_role": "",
        "ai_instruction": "",
        "ai_output_rule": "",
    }


def _parse_int_limit(val_raw, default_val: int = 0) -> int:
    raw = str(val_raw if val_raw is not None else "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return max(0, int(default_val or 0))
    low = raw.replace(" ", "").replace("　", "").lower()
    if low in ("無制限", "unlimited", "制限なし", "なし", "off"):
        return 0
    m = re.search(r'(\d+)', raw)
    if not m:
        return max(0, int(default_val or 0))
    try:
        return max(0, int(m.group(1)))
    except Exception:
        return max(0, int(default_val or 0))


def _split_fixed_text_blocks(raw_val: str) -> list[str]:
    text = str(raw_val or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not text:
        return []
    if re.search(r'(?:^|\n)\s*---+\s*(?:\n|$)', text):
        parts = re.split(r'(?:^|\n)\s*---+\s*(?:\n|$)', text)
    else:
        parts = text.split("\n")
    out: list[str] = []
    for p in parts:
        cleaned = p.strip()
        if cleaned and cleaned not in out:
            out.append(cleaned)
    return out


def _parse_float_days(val_raw, default_val: float = 7.0) -> float:
    raw = str(val_raw if val_raw is not None else "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return max(0.0, float(default_val))
    low = raw.lower()
    m = re.search(r'(\d+(?:\.\d+)?)', raw)
    if not m:
        return max(0.0, float(default_val))
    try:
        num = float(m.group(1))
    except Exception:
        return max(0.0, float(default_val))
    if "時間" in low or re.search(r'(?:hour|hr|h)\b', low):
        return max(0.0, num / 24.0)
    return max(0.0, num)


def _parse_float_hours(val_raw, default_val: float = 12.0) -> float:
    raw = str(val_raw if val_raw is not None else "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return max(0.0, float(default_val))
    low = raw.lower()
    if any(k in low for k in ("当日停止", "今日停止", "本日停止", "endofday", "today")):
        return 0.0
    m = re.search(r'(\d+(?:\.\d+)?)', raw)
    if not m:
        return max(0.0, float(default_val))
    try:
        num = float(m.group(1))
    except Exception:
        return max(0.0, float(default_val))
    if "分" in low or re.search(r'(?:min|m)\b', low):
        return max(0.0, num / 60.0)
    if "日" in low or re.search(r'(?:day|d)\b', low):
        return max(0.0, num * 24.0)
    return max(0.0, num)


def _parse_float_minutes(val_raw, default_val: float = 0.0) -> float:
    raw = str(val_raw if val_raw is not None else "").translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return max(0.0, float(default_val))
    low = raw.lower()
    if low in ("off", "none", "なし", "待機なし", "無効"):
        return 0.0
    m = re.search(r'(\d+(?:\.\d+)?)', raw)
    if not m:
        return max(0.0, float(default_val))
    try:
        num = float(m.group(1))
    except Exception:
        return max(0.0, float(default_val))
    if "秒" in low or re.search(r'(?:sec|s)\b', low):
        return max(0.0, num / 60.0)
    if "時間" in low or re.search(r'(?:hour|hrs|hr|h)\b', low):
        return max(0.0, num * 60.0)
    return max(0.0, num)


def normalize_tri_state_bool(val, invert: bool = False):
    """GUI連動(None) / 有効(True) / 無効(False) を柔軟にパース"""
    if val is None:
        return None
    s = str(val).translate(_FULLWIDTH_TRANS).strip()
    if not s:
        return None
    sc = s.replace(" ", "").replace("　", "").replace("_", "").lower()
    if sc in ("gui連動", "gui", "auto", "連動", "既定", "デフォルト", "default", "-"):
        return None
    res_b = None
    if sc.startswith("0") or sc in ("off", "false", "no", "n", "無効", "非表示", "なし", "ヘッドレス", "headless", "×"):
        res_b = False
    elif sc.startswith("1") or sc in ("on", "true", "yes", "y", "有効", "表示", "実行", "あり", "○", "〇", "o"):
        res_b = True
    if res_b is None:
        return None
    return (not res_b) if invert else res_b


def normalize_media_block_mode(val, default: str = "2") -> str:
    """
    通信軽量化・メディアブロック方式を正規化:
      '2' = 安全軽量（推奨初期値: タイムラインの画像・動画のみ遮断 / Webフォント・UIアイコンは通常読込）
      '1' = 全遮断（画像・動画・フォント等をすべて遮断）
      '0' = 通常読込（遮断なし）
    """
    eff_def = str(default or "2").strip()
    if eff_def not in ("0", "1", "2"):
        eff_def = "2"
    if val is None:
        return eff_def
    if isinstance(val, bool):
        return "2" if val else "0"
    if isinstance(val, (int, float)):
        try:
            iv = int(val)
            if iv in (0, 1, 2):
                return str(iv)
        except Exception:
            pass
    raw = str(val).translate(_FULLWIDTH_TRANS).strip()
    if not raw:
        return eff_def
    low = raw.replace(" ", "").replace("　", "").replace("_", "").lower()
    if "安全軽量" in low or low in ("2", "2.0", "safe", "safelight", "light"):
        return "2"
    if "全遮断" in low or low in ("1", "1.0", "all", "full", "blockall"):
        return "1"
    if any(k in low for k in ("通常読込", "通常", "normal")) or low in ("0", "0.0", "false", "off", "no", "無効", "なし"):
        return "0"
    if low.startswith("2"):
        return "2"
    if low.startswith("1"):
        return "1"
    if low.startswith("0"):
        return "0"
    if low in ("true", "yes", "on", "有効"):
        return "2"
    return eff_def


def normalize_warmup_mode_excel(val) -> str:
    """ウォームアップ設定値を正規化 (""=GUI連動 / "always" / "startup_only" / "wait_only" / "migration" / "off")"""
    if val is None:
        return ""
    s = str(val).translate(_FULLWIDTH_TRANS).strip()
    if not s:
        return ""
    sc = s.replace(" ", "").replace("　", "").replace("_", "").lower()
    if sc in ("gui連動", "gui", "auto", "連動", "既定", "デフォルト", "default", "-"):
        return ""
    if sc.startswith("0") or sc in ("off", "false", "no", "無効", "なし", "しない"):
        return "off"
    if any(k in sc for k in ("起動時のみ", "startuponly", "startup_only")) or sc == "startup":
        return "startup_only"
    if any(k in sc for k in ("待機中のみ", "waitonly", "wait_only")) or sc in ("wait", "待機中", "2"):
        return "wait_only"
    if any(k in sc for k in ("移行直後", "移行時", "migration", "rebind")) or sc == "3":
        return "migration"
    if any(k in sc for k in ("起動時", "毎回", "always")) or sc.startswith("1") or sc in ("on", "true", "yes", "有効"):
        return "always"
    return ""


def normalize_target_filter_mode(val: str) -> str:
    s = str(val if val is not None else "").translate(_FULLWIDTH_TRANS).strip().lower()
    sc = s.replace(" ", "").replace("　", "").replace("_", "")
    if not sc or sc.startswith("0") or sc in ("off", "none", "false", "なし", "無効", "通常"):
        return "off"
    if sc.startswith("2") or any(k in sc for k in ("抽出", "保存のみ", "リスト化", "extract")):
        return "extract_only"
    if sc.startswith("1") or any(k in sc for k in ("判定して実行", "選別", "フィルタ", "on", "true", "yes", "有効", "実行", "filter")):
        return "filter_and_run"
    return "off"


def parse_ng_words_list(raw_words: str) -> list[str]:
    raw = str(raw_words or "").strip()
    if not raw or raw.lower() in ("off", "none", "false", "0", "なし", "無効"):
        return []
    seen = set()
    out = []
    for tok in re.split(r"[,、\r\n]+", raw):
        w = tok.strip()
        if w and w.lower() not in seen:
            seen.add(w.lower())
            out.append(w)
    return out


_EXCEL_FONT_NAME = "Meiryo UI"
_EXCEL_PRESERVE_LIST_ROWS = 500
_BAD_FALLBACK_FONTS = {"calibri", "aptos", "aptos narrow", "arial", "yu gothic", "游ゴシック", "ms pgothic", "ｍｓ ｐゴシック"}


def _rgb_hex6(color_obj) -> str:
    if not color_obj:
        return ""
    try:
        if getattr(color_obj, "type", None) == "rgb" and getattr(color_obj, "rgb", None):
            s = str(color_obj.rgb).strip().upper()
            if len(s) == 8:
                return s[2:]
            if len(s) == 6:
                return s
    except Exception:
        pass
    return ""


def _border_has_all_sides(border_obj) -> bool:
    if not border_obj:
        return False
    try:
        return bool(
            getattr(border_obj.top, "style", None)
            and getattr(border_obj.left, "style", None)
            and getattr(border_obj.bottom, "style", None)
            and getattr(border_obj.right, "style", None)
        )
    except Exception:
        return False


def _normalize_cell_value_for_digest(v) -> str:
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _sheet_values_digest_entry(ws) -> list:
    non_empty = []
    for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        for c_idx, val in enumerate(row, start=1):
            norm = _normalize_cell_value_for_digest(val)
            if norm:
                non_empty.append([r_idx, c_idx, norm])
    return [str(ws.title or ""), non_empty]


def compute_excel_file_content_digest(file_path: str) -> str:
    """書式・空行に左右されない、シート名と非空セル値のみに基づくハッシュ"""
    if not file_path or not os.path.isfile(file_path):
        return ""
    wb = None
    tmp_copy = ""
    try:
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        except PermissionError:
            tmp_copy = os.path.join(tempfile.gettempdir(), f"fp_{os.getpid()}_{os.path.basename(file_path)}")
            shutil.copy2(file_path, tmp_copy)
            wb = openpyxl.load_workbook(tmp_copy, data_only=True, read_only=True)
        payload = [_sheet_values_digest_entry(wb[name]) for name in wb.sheetnames]
        raw = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()
    except Exception:
        return ""
    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass
        if tmp_copy and os.path.isfile(tmp_copy):
            try:
                os.remove(tmp_copy)
            except Exception:
                pass


def _has_right_side_list(ws) -> bool:
    """旧Plan 1形式の右側リスト列(M〜S列)を持つシートかどうかを判定"""
    if ws is None:
        return False
    try:
        for row in ws.iter_rows(min_row=1, max_row=6, values_only=True):
            if not row or len(row) < 13:
                continue
            for c_val in row[12:19]:
                cs = str(c_val or "").strip()
                if cs.startswith("【") or cs in ("固定文章挿入", "検索キーワード", "検索タイプ", "リプURL", "フォローURL", "固定文章 (本文)"):
                    return True
    except Exception:
        pass
    return False


def _has_vertical_list_sections(raw_rows) -> bool:
    """案2 縦並び統合シート（動作パラメータの下に【検索キーワード】【リプURL】【フォローURL】【固定文章設定】を持つか）判定"""
    if not raw_rows:
        return False
    for row in raw_rows:
        if not row:
            continue
        c0 = str(row[0] or "").strip()
        if not c0.startswith("【"):
            continue
        c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
        if any(k in c0_clean for k in ("検索キーワード", "リプurl", "フォローurl", "固定文章")):
            return True
    return False


_DEFAULT_PROMPT_FIELD_ORDER = [
    "free_prompt",
    "intro",
    "role",
    "purpose",
    "target_criteria",
    "character",
    "knowledge_db",
    "post_format",
    "no_send_condition",
    "instruction",
    "selection_rule",
    "cta",
    "tone_style",
    "ng_rules",
    "output_rule",
]


def _is_combined_action_sheet(ws) -> bool:
    """統合アクションシート（Plan 1 右側リスト型 / 案2 縦並びリスト型：DM / リプライ / 引用リツイート）かどうかを判定"""
    if ws is None:
        return False
    t_clean = str(getattr(ws, "title", "") or "").replace(" ", "").replace("　", "").replace("_", "").lower()
    if t_clean not in ("dm", "リプライ", "リプ", "引用rt", "引用リツイート"):
        return False
    try:
        for row in ws.iter_rows(min_row=1, max_row=8, values_only=True):
            if not row:
                continue
            a_val = str(row[0] or "").strip()
            if a_val.startswith(("【動作パラメータ", "【統合設定", "【詳細設定", "▼", "クイック移動")):
                return True
            if any(k in a_val.replace(" ", "").replace("　", "") for k in ("命令実行", "実行モード", "AIプロンプト")):
                return True
            if len(row) >= 13:
                for c_val in row[12:19]:
                    cs = str(c_val or "").strip()
                    if cs.startswith("【") or cs in ("固定文章挿入", "検索キーワード", "検索タイプ", "リプURL", "フォローURL", "固定文章 (本文)"):
                        return True
    except Exception:
        pass
    return False


def normalize_workbook_styles(wb, repair_buffer_rows: bool = True) -> bool:
    """
    切り抜き(Ctrl+X)・行削除等で壊れたフォント(Calibri等)・背景色・枠線・配置を
    全シート規定の Meiryo UI 10pt ＋ 指定カラー構造へ安全修復する（文字・値は一切変更しない）。
    変更が発生した場合のみ True を返す。
    """
    if wb is None:
        return False
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

    changed = False

    # 1. Workbookの標準スタイル (Normal / fontId=0) を Meiryo UI 10pt に固定
    try:
        named_styles = getattr(wb, "_named_styles", None)
        if named_styles:
            for st in named_styles:
                if getattr(st, "name", "") == "Normal":
                    cur_f = getattr(st, "font", None)
                    cur_name = str(getattr(cur_f, "name", "") or "").strip()
                    cur_sz = getattr(cur_f, "size", None)
                    if cur_name != _EXCEL_FONT_NAME or cur_sz != 10:
                        st.font = Font(name=_EXCEL_FONT_NAME, size=10, bold=False, color="1E293B")
                        changed = True
    except Exception:
        pass

    fill_cache = {}
    font_cache = {}
    border_cache = {}
    align_cache = {}

    def _get_fill(hex6: str):
        f = fill_cache.get(hex6)
        if f is None:
            f = PatternFill(start_color=hex6, end_color=hex6, fill_type="solid")
            fill_cache[hex6] = f
        return f

    def _get_font(size: int = 10, bold: bool = False, color: str = "1E293B"):
        k = (int(size), bool(bold), str(color).upper())
        f = font_cache.get(k)
        if f is None:
            f = Font(name=_EXCEL_FONT_NAME, size=k[0], bold=k[1], color=k[2])
            font_cache[k] = f
        return f

    def _get_border(hex6: str = "CBD5E1"):
        k = str(hex6).upper()
        b = border_cache.get(k)
        if b is None:
            side = Side(style="thin", color=k)
            b = Border(top=side, left=side, bottom=side, right=side)
            border_cache[k] = b
        return b

    def _get_align(horizontal: str = "left", vertical: str = "middle", wrap_text: bool = True):
        k = (str(horizontal or "left"), str(vertical or "middle"), bool(wrap_text))
        a = align_cache.get(k)
        if a is None:
            a = Alignment(horizontal=k[0], vertical=k[1], wrap_text=k[2])
            align_cache[k] = a
        return a

    def _ensure_cell(
        cell,
        fill_hex: str = None,
        font_color: str = "1E293B",
        bold: bool = False,
        size: int = 10,
        align: str = "left",
        vertical: str = "middle",
        wrap_text: bool = True,
        border_hex: str = "CBD5E1",
        force_fill: bool = False,
        force_align: bool = False,
    ):
        nonlocal changed
        cf = getattr(cell, "font", None)
        cf_name = str(getattr(cf, "name", "") or "").strip()
        cf_sz = getattr(cf, "size", None)
        cf_bold = bool(getattr(cf, "bold", False))
        cf_rgb = _rgb_hex6(getattr(cf, "color", None))
        has_link = bool(getattr(cell, "hyperlink", None))
        if has_link:
            if cf is None or not cf_name or cf_name.lower() in _BAD_FALLBACK_FONTS or cf_name != _EXCEL_FONT_NAME:
                cell.font = Font(
                    name=_EXCEL_FONT_NAME,
                    size=cf_sz or 9,
                    bold=True,
                    underline=getattr(cf, "underline", None) or "single",
                    color=(cf_rgb if cf_rgb else "1D4ED8"),
                )
                changed = True
        elif (
            cf is None
            or not cf_name
            or cf_name.lower() in _BAD_FALLBACK_FONTS
            or cf_name != _EXCEL_FONT_NAME
            or cf_sz != size
            or cf_bold != bool(bold)
            or (font_color and cf_rgb != font_color.upper())
        ):
            cell.font = _get_font(size=size, bold=bold, color=font_color)
            changed = True

        if fill_hex:
            cfill = getattr(cell, "fill", None)
            has_solid = bool(cfill and getattr(cfill, "fill_type", None) == "solid")
            cur_bg = _rgb_hex6(getattr(cfill, "fgColor", None) or getattr(cfill, "start_color", None))
            if (not has_solid) or (force_fill and cur_bg != fill_hex.upper()):
                cell.fill = _get_fill(fill_hex)
                changed = True

        if border_hex and not _border_has_all_sides(getattr(cell, "border", None)):
            cell.border = _get_border(border_hex)
            changed = True

        calign = getattr(cell, "alignment", None)
        if (
            calign is None
            or not getattr(calign, "horizontal", None)
            or not getattr(calign, "vertical", None)
            or (force_align and (calign.horizontal != align or calign.vertical != vertical or bool(calign.wrap_text) != bool(wrap_text)))
        ):
            cell.alignment = _get_align(horizontal=align, vertical=vertical, wrap_text=wrap_text)
            changed = True

    def _ensure_col_dim(ws, col_idx: int, width: float = None, fill_hex: str = None, font_color: str = "1E293B", bold: bool = False, align: str = "left", vertical: str = "middle", wrap_text: bool = True, border_hex: str = "CBD5E1"):
        nonlocal changed
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        cd = ws.column_dimensions[col_letter]
        if width is not None and (cd.width is None or cd.width <= 0):
            cd.width = width
            changed = True
        cf = getattr(cd, "font", None)
        cf_name = str(getattr(cf, "name", "") or "").strip()
        if cf is None or cf_name != _EXCEL_FONT_NAME or getattr(cf, "size", None) != 10:
            cd.font = _get_font(size=10, bold=bold, color=font_color)
            changed = True
        if fill_hex:
            cfill = getattr(cd, "fill", None)
            if not cfill or getattr(cfill, "fill_type", None) != "solid" or _rgb_hex6(getattr(cfill, "fgColor", None)) != fill_hex.upper():
                cd.fill = _get_fill(fill_hex)
                changed = True
        if border_hex and not _border_has_all_sides(getattr(cd, "border", None)):
            cd.border = _get_border(border_hex)
            changed = True
        calign = getattr(cd, "alignment", None)
        if calign is None or getattr(calign, "horizontal", None) != align or getattr(calign, "vertical", None) != vertical:
            cd.alignment = _get_align(horizontal=align, vertical=vertical, wrap_text=wrap_text)
            changed = True

    def _find_last_data_row(ws, max_col: int) -> int:
        last_r = 1
        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, max_col + 1):
                v = ws.cell(row=r_idx, column=c_idx).value
                if v is not None and str(v).strip() != "":
                    last_r = r_idx
                    break
        return last_r

    def _normalize_list_sheet(ws, header_fill: str, col_specs: list[tuple[float, str, str, bool]]):
        nonlocal changed
        # col_specs: [(width, fill_hex, align, bold), ...]
        num_cols = len(col_specs)
        for c_idx, (w_val, f_hex, al_val, is_b) in enumerate(col_specs, start=1):
            _ensure_col_dim(ws, c_idx, width=w_val, fill_hex=f_hex, font_color="1E293B", bold=is_b, align=al_val, vertical="middle", wrap_text=True, border_hex="CBD5E1")
        if ws.row_dimensions[1].height is None:
            ws.row_dimensions[1].height = 26
            changed = True
        for c_idx, (_w, _f, al_val, _b) in enumerate(col_specs, start=1):
            _ensure_cell(
                ws.cell(row=1, column=c_idx),
                fill_hex=header_fill,
                font_color="FFFFFF",
                bold=True,
                size=10,
                align=al_val,
                vertical="middle",
                wrap_text=True,
                border_hex="94A3B8",
                force_fill=True,
                force_align=True,
            )
        last_data = _find_last_data_row(ws, num_cols)
        target_rows = max(_EXCEL_PRESERVE_LIST_ROWS, last_data + 50, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
        for r_idx in range(2, target_rows + 1):
            if ws.row_dimensions[r_idx].height is None:
                ws.row_dimensions[r_idx].height = 22
                changed = True
            first_v = str(ws.cell(row=r_idx, column=1).value or "").strip()
            is_note_row = first_v.startswith(("【", "※", "(", "（"))
            if is_note_row:
                for c_idx in range(1, num_cols + 1):
                    _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=None, font_color="1E293B", bold=(c_idx == 1), size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1")
                continue
            for c_idx, (_w, f_hex, al_val, is_b) in enumerate(col_specs, start=1):
                _ensure_cell(
                    ws.cell(row=r_idx, column=c_idx),
                    fill_hex=f_hex,
                    font_color="1E293B",
                    bold=is_b,
                    size=10,
                    align=al_val,
                    vertical="middle",
                    wrap_text=True,
                    border_hex="CBD5E1",
                    force_fill=True,
                    force_align=True,
                )

    for ws in wb.worksheets:
        title = str(ws.title or "").strip()
        t_clean = title.replace(" ", "").replace("　", "").replace("_", "").lower()

        # 1. アカウント設定
        if t_clean in ("アカウント設定", "アカウント一覧", "accounts"):
            _normalize_list_sheet(
                ws,
                "047857",
                [
                    (24, "ECFDF5", "left", True),
                    (26, "FFFFFF", "left", False),
                    (36, "F8FAFC", "left", False),
                    (26, "F0FDF4", "right", False),
                ],
            )
            continue

        # 2. 窓数
        if "窓数" in t_clean:
            _ensure_col_dim(ws, 1, width=18, fill_hex="CCFBF1", font_color="0F172A", bold=True, align="right", border_hex="5EEAD4")
            _ensure_col_dim(ws, 2, width=66, fill_hex="F8FAFC", font_color="475569", bold=False, align="left", border_hex="CBD5E1")
            _ensure_cell(ws.cell(row=1, column=1), fill_hex="0F766E", font_color="FFFFFF", bold=True, align="right", border_hex="94A3B8", force_fill=True, force_align=True)
            _ensure_cell(ws.cell(row=1, column=2), fill_hex="0F766E", font_color="FFFFFF", bold=True, align="left", border_hex="94A3B8", force_fill=True, force_align=True)
            _ensure_cell(ws.cell(row=2, column=1), fill_hex="CCFBF1", font_color="0F172A", bold=True, size=11, align="right", border_hex="5EEAD4", force_fill=True, force_align=True)
            _ensure_cell(ws.cell(row=2, column=2), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", border_hex="CBD5E1", force_fill=True, force_align=True)
            continue

        # 2.5. Plan 2: 共通設定・NG語句
        if t_clean in ("共通設定ng語句", "共通設定・ng語句", "共通設定"):
            op_widths = [40, 48, 22, 18, 18, 20, 20, 20, 18, 20, 44]
            for idx, w_val in enumerate(op_widths, start=1):
                _ensure_col_dim(
                    ws,
                    idx,
                    width=w_val,
                    fill_hex="F1F5F9" if idx == 1 else ("FFFFFF" if idx == 2 else "F8FAFC"),
                    font_color="1E293B",
                    bold=(idx == 1),
                    align="right" if idx == 2 else "left",
                    vertical="middle",
                    wrap_text=True,
                    border_hex="CBD5E1",
                )
            last_data = _find_last_data_row(ws, 11)
            cur_sec = "ad"
            ng_header_row = None
            for r_idx in range(1, last_data + 1):
                a_txt = str(ws.cell(row=r_idx, column=1).value or "").strip()
                has_any = any(ws.cell(row=r_idx, column=c).value not in (None, "") for c in range(1, 12))
                if not has_any and ng_header_row is None:
                    continue
                if "クイック移動" in a_txt:
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="E2E8F0", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                    for c_idx in range(2, 12):
                        c_obj = ws.cell(row=r_idx, column=c_idx)
                        has_hl = bool(getattr(c_obj, "hyperlink", None)) or bool(str(c_obj.value or "").strip())
                        _ensure_cell(c_obj, fill_hex="EFF6FF" if has_hl else "F8FAFC", font_color="1D4ED8" if has_hl else "64748B", bold=has_hl, size=9 if has_hl else 10, align="center" if has_hl else "left", vertical="middle", wrap_text=False, border_hex="93C5FD" if has_hl else "CBD5E1", force_fill=False)
                elif a_txt.startswith("【"):
                    if "ai出力ng" in a_txt.lower():
                        cur_sec = "ng"
                        sec_fill = "991B1B"
                    elif "高度ガード" in a_txt or "凍結" in a_txt:
                        cur_sec = "sg"
                        sec_fill = "0F766E"
                    else:
                        cur_sec = "ad"
                        sec_fill = "312E81"
                    for c_idx in range(1, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=sec_fill, font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex=sec_fill, force_fill=False)
                elif a_txt in ("検知対策項目", "高度凍結回避項目") or "ng語句" in a_txt.lower():
                    if "ng語句" in a_txt.lower():
                        cur_sec = "ng"
                        ng_header_row = r_idx
                        c1_fill, c2_fill = "7F1D1D", "B91C1C"
                    elif a_txt == "高度凍結回避項目":
                        cur_sec = "sg"
                        c1_fill, c2_fill = "134E4A", "0D9488"
                    else:
                        cur_sec = "ad"
                        c1_fill, c2_fill = "1E1B4B", "3730A3"
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex=c1_fill, font_color="FFFFFF", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex=c2_fill, font_color="FFFFFF", bold=True, size=10, align="right", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="475569", font_color="FFFFFF", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                elif cur_sec == "ng" and ng_header_row is not None:
                    break
                else:
                    c1_f = "CCFBF1" if cur_sec == "sg" else "E0E7FF"
                    c1_fc = "134E4A" if cur_sec == "sg" else "1E1B4B"
                    c1_b = "14B8A6" if cur_sec == "sg" else "A5B4FC"
                    c2_f = "F0FDFA" if cur_sec == "sg" else "EEF2FF"
                    c2_b = "0D9488" if cur_sec == "sg" else "818CF8"
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex=c1_f, font_color=c1_fc, bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex=c1_b, force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex=c2_f, font_color="0F172A", bold=True, size=10, align="right", vertical="middle", wrap_text=False, border_hex=c2_b, force_fill=False)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=False)
            if ng_header_row is not None:
                ng_end = max(ng_header_row + 300, last_data + 50, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
                for r_idx in range(ng_header_row + 1, ng_end + 1):
                    if ws.row_dimensions[r_idx].height is None:
                        ws.row_dimensions[r_idx].height = 24
                        changed = True
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="FFF1F2", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=True, force_align=True)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FEF2F2", font_color="0F172A", bold=True, size=10, align="right", vertical="middle", wrap_text=False, border_hex="CBD5E1", force_fill=True, force_align=True)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=True, force_align=True)
            continue

        # 2.6. Plan 2: DM_リスト / リプライ_リスト / 引用RT_リスト
        if t_clean in ("dmリスト", "リプライリスト", "リプリスト", "引用rtリスト", "引用リツイートリスト"):
            if "dm" in t_clean:
                hdr_c, body_f = "047857", "EEF2FF"
            elif "引用" in t_clean:
                hdr_c, body_f = "BE185D", "FFF1F2"
            else:
                hdr_c, body_f = "B45309", "FFFBEB"
            list_col_specs = [
                (28, "F0FDF4", "left", True),
                (15, "DCFCE7", "right", True),
                (40, "F0F9FF", "left", False),
                (40, "F0FDFA", "left", False),
                (56, body_f, "left", False),
                (26, "F8FAFC", "left", True),
                (32, "F8FAFC", "left", False),
            ]
            for c_idx, (w_val, f_hex, al_val, is_b) in enumerate(list_col_specs, start=1):
                _ensure_col_dim(ws, c_idx, width=w_val, fill_hex=f_hex, font_color="1E293B", bold=is_b, align=al_val, vertical="middle", wrap_text=(c_idx != 2), border_hex="CBD5E1")
            r1_a = str(ws.cell(row=1, column=1).value or "").strip()
            r2_a = str(ws.cell(row=2, column=1).value or "").strip()
            has_banner_layout = r1_a.startswith("【") or r2_a == "固定文章挿入"
            data_start_row = 5 if has_banner_layout else 2
            if has_banner_layout:
                if ws.row_dimensions[1].height is None:
                    ws.row_dimensions[1].height = 26
                    changed = True
                for c_idx in range(1, 8):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex=hdr_c, force_fill=True)
                _ensure_cell(ws.cell(row=2, column=1), fill_hex="FEF9C3", font_color="713F12", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="F59E0B", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=2, column=2), fill_hex="FEF3C7", font_color="92400E", bold=True, size=10, align="center", vertical="middle", wrap_text=False, border_hex="D97706", force_fill=True, force_align=True)
                for c_idx in range(3, 8):
                    _ensure_cell(ws.cell(row=2, column=c_idx), fill_hex="FFFBEB", font_color="78350F", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="FDE68A", force_fill=True, force_align=True)
                for c_idx, (_w, _f, al_val, _b) in enumerate(list_col_specs, start=1):
                    _ensure_cell(ws.cell(row=4, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align=al_val, vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=True, force_align=True)
            else:
                for c_idx, (_w, _f, al_val, _b) in enumerate(list_col_specs, start=1):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align=al_val, vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=True, force_align=True)
            last_data = _find_last_data_row(ws, 7)
            target_rows = max(_EXCEL_PRESERVE_LIST_ROWS + (4 if has_banner_layout else 0), last_data + 54, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
            for r_idx in range(data_start_row, target_rows + 1):
                if ws.row_dimensions[r_idx].height is None:
                    ws.row_dimensions[r_idx].height = 22
                    changed = True
                for c_idx, (_w, f_hex, al_val, is_b) in enumerate(list_col_specs, start=1):
                    _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=f_hex, font_color="1E293B", bold=is_b, size=10, align=al_val, vertical="middle", wrap_text=(c_idx != 2), border_hex="CBD5E1", force_fill=True, force_align=True)
            continue

        # 3. 検索_* / 検索キーワード
        if t_clean.startswith("検索") or "検索キーワード" in t_clean:
            hdr_c = "15803D" if "リプライ" in t_clean else ("065F46" if ("引用" in t_clean or "quote" in t_clean) else "047857")
            _normalize_list_sheet(
                ws,
                hdr_c,
                [
                    (34, "F0FDF4", "left", True),
                    (18, "DCFCE7", "right", True),
                    (42, "F8FAFC", "left", False),
                ],
            )
            continue

        # 4. リプURL_* / URLリスト_リプライ
        if t_clean.startswith("リプurl") or "urlリストリプライ" in t_clean:
            hdr_c = "1D4ED8" if "リプライ" in t_clean else ("4338CA" if ("引用" in t_clean or "quote" in t_clean) else "0369A1")
            _normalize_list_sheet(
                ws,
                hdr_c,
                [
                    (52, "F0F9FF", "left", False),
                    (40, "F8FAFC", "left", False),
                ],
            )
            continue

        # 5. フォローURL_* / URLリスト_フォロー
        if t_clean.startswith("フォローurl") or "urlリストフォロー" in t_clean:
            hdr_c = "0E7490" if "リプライ" in t_clean else ("115E59" if ("引用" in t_clean or "quote" in t_clean) else "0F766E")
            _normalize_list_sheet(
                ws,
                hdr_c,
                [
                    (52, "F0FDFA", "left", False),
                    (40, "F8FAFC", "left", False),
                ],
            )
            continue

        # 6. AI出力NG語句 / NG語句（新バナー＋ナビバー構成＆旧1行ヘッダー互換）
        if t_clean in ("ai出力ng語句", "ai出力ngワード", "出力ng語句", "出力ngワード", "ng語句", "aing語句"):
            r1_a = str(ws.cell(row=1, column=1).value or "").strip()
            r2_a = str(ws.cell(row=2, column=1).value or "").strip()
            has_nav_layout = r1_a.startswith("【") or "クイック移動" in r2_a
            if has_nav_layout:
                ng_widths = [52, 20, 42] + [18] * 8
                for c_idx, w_val in enumerate(ng_widths[:max(3, min(ws.max_column, 11))], start=1):
                    _ensure_col_dim(ws, c_idx, width=w_val, fill_hex="FFF1F2" if c_idx == 1 else ("FEF2F2" if c_idx == 2 else "F8FAFC"), font_color="1E293B", bold=(c_idx in (1, 2)), align="right" if c_idx == 2 else "left", vertical="middle", wrap_text=True, border_hex="CBD5E1")
                for c_idx in range(1, max(3, min(ws.max_column, 11)) + 1):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex="991B1B", font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex="991B1B", force_fill=False)
                _ensure_cell(ws.cell(row=2, column=1), fill_hex="E2E8F0", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                for c_idx in range(2, 12):
                    c_obj = ws.cell(row=2, column=c_idx)
                    has_hl = bool(getattr(c_obj, "hyperlink", None)) or bool(str(c_obj.value or "").strip())
                    _ensure_cell(c_obj, fill_hex="EFF6FF" if has_hl else "F8FAFC", font_color="1D4ED8" if has_hl else "64748B", bold=has_hl, size=9 if has_hl else 10, align="center" if has_hl else "left", vertical="middle", wrap_text=False, border_hex="93C5FD" if has_hl else "CBD5E1", force_fill=False)
                _ensure_cell(ws.cell(row=3, column=1), fill_hex="7F1D1D", font_color="FFFFFF", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                _ensure_cell(ws.cell(row=3, column=2), fill_hex="B91C1C", font_color="FFFFFF", bold=True, size=10, align="right", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                for c_idx in range(3, 12):
                    _ensure_cell(ws.cell(row=3, column=c_idx), fill_hex="475569", font_color="FFFFFF", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                last_data = _find_last_data_row(ws, 11)
                ng_end = max(304, last_data + 50, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
                for r_idx in range(4, ng_end + 1):
                    if ws.row_dimensions[r_idx].height is None:
                        ws.row_dimensions[r_idx].height = 24
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="FFF1F2", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=True, force_align=True)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FEF2F2", font_color="0F172A", bold=True, size=10, align="right", vertical="middle", wrap_text=False, border_hex="CBD5E1", force_fill=True, force_align=True)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=True, force_align=True)
            else:
                _normalize_list_sheet(
                    ws,
                    "991B1B",
                    [
                        (52, "FFF1F2", "left", True),
                        (20, "FEF2F2", "right", True),
                        (42, "F8FAFC", "left", False),
                    ],
                )
            continue

        # 7. DM固定文章 / リプライ固定文章 / 引用リツイート固定文章
        if t_clean in ("dm固定文章", "リプライ固定文章", "引用リツイート固定文章", "引用rt固定文章"):
            if "dm" in t_clean:
                hdr_c, body_f = "4338CA", "EEF2FF"
            elif "引用" in t_clean:
                hdr_c, body_f = "BE123C", "FFF1F2"
            else:
                hdr_c, body_f = "B45309", "FFFBEB"
            _ensure_col_dim(ws, 1, width=68, fill_hex=body_f, font_color="1E293B", bold=False, align="left")
            _ensure_col_dim(ws, 2, width=28, fill_hex="F8FAFC", font_color="1E293B", bold=True, align="left")
            _ensure_col_dim(ws, 3, width=58, fill_hex="F8FAFC", font_color="1E293B", bold=False, align="left")

            r1_a = str(ws.cell(row=1, column=1).value or "").strip()
            has_banner_layout = r1_a.startswith("【") or "挿入設定" in r1_a or str(ws.cell(row=2, column=1).value or "").strip() == "固定文章挿入"
            data_start_row = 5 if has_banner_layout else 2
            if has_banner_layout:
                for c_idx in range(1, 4):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=11, align="left", border_hex=hdr_c, force_fill=True)
                _ensure_cell(ws.cell(row=2, column=1), fill_hex="FEF9C3", font_color="713F12", bold=True, size=10, align="left", border_hex="F59E0B", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=2, column=2), fill_hex="FEF3C7", font_color="92400E", bold=True, size=10, align="center", border_hex="D97706", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=2, column=3), fill_hex="FFFBEB", font_color="78350F", bold=False, size=10, align="left", border_hex="FDE68A", force_fill=True, force_align=True)
                for c_idx in range(1, 4):
                    _ensure_cell(ws.cell(row=4, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align="left", border_hex="94A3B8", force_fill=True, force_align=True)
            else:
                for c_idx in range(1, 4):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align="left", border_hex="94A3B8", force_fill=True, force_align=True)

            last_data = _find_last_data_row(ws, 3)
            target_rows = max(_EXCEL_PRESERVE_LIST_ROWS + (4 if has_banner_layout else 0), last_data + 50, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
            for r_idx in range(data_start_row, target_rows + 1):
                if ws.row_dimensions[r_idx].height is None:
                    ws.row_dimensions[r_idx].height = 24
                _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex=body_f, font_color="1E293B", bold=False, size=10, align="left", border_hex="CBD5E1", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="F8FAFC", font_color="1E293B", bold=True, size=10, align="left", border_hex="CBD5E1", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=r_idx, column=3), fill_hex="F8FAFC", font_color="1E293B", bold=False, size=10, align="left", border_hex="CBD5E1", force_fill=True, force_align=True)
            continue

        # 8. ターゲット履歴 / ターゲット一覧 / ターゲットリスト
        if t_clean in ("ターゲット履歴", "ターゲット一覧", "ターゲットリスト"):
            max_c = max(6, min(ws.max_column, 10))
            t_specs = [
                (22, "ECFDF5", "left", True),
                (42, "F0F9FF", "left", False),
                (34, "F8FAFC", "left", False),
                (14, "FEFCE8", "left", True),
                (42, "F8FAFC", "left", False),
                (36, "F8FAFC", "left", False),
            ]
            while len(t_specs) < max_c:
                t_specs.append((24, "F8FAFC", "left", False))
            _normalize_list_sheet(ws, "0F766E", t_specs[:max_c])
            continue

        # 8.5. 送信ログ（新8列仕様・ナビバー付き/旧1行ヘッダー/旧9列互換）
        if t_clean in ("送信ログ", "送信履歴", "sentlog", "sentlogs"):
            r1_a = str(ws.cell(row=1, column=1).value or "").strip()
            r2_a = str(ws.cell(row=2, column=1).value or "").strip()
            has_nav_layout = r1_a.startswith("【") or "クイック移動" in r2_a
            if has_nav_layout:
                log_specs = [
                    (20, "FFFFFF", "left", True),
                    (16, "E0F2FE", "center", True),
                    (40, "F8FAFC", "left", False),
                    (58, "FFFFFF", "left", False),
                    (26, "FAF5FF", "center", True),
                    (14, "ECFDF5", "center", True),
                    (20, "F0F9FF", "center", False),
                    (20, "FFF1F2", "center", False),
                ]
                for c_idx, (w_val, f_hex, al_val, is_b) in enumerate(log_specs, start=1):
                    _ensure_col_dim(ws, c_idx, width=w_val, fill_hex=f_hex, font_color="1E293B", bold=is_b, align=al_val, vertical="middle", wrap_text=True, border_hex="CBD5E1")
                for c_idx in range(1, 9):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex="0284C7", font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex="0284C7", force_fill=False)
                _ensure_cell(ws.cell(row=2, column=1), fill_hex="E2E8F0", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                for c_idx in range(2, 9):
                    c_obj = ws.cell(row=2, column=c_idx)
                    has_hl = bool(getattr(c_obj, "hyperlink", None)) or bool(str(c_obj.value or "").strip())
                    _ensure_cell(c_obj, fill_hex="EFF6FF" if has_hl else "F8FAFC", font_color="1D4ED8" if has_hl else "64748B", bold=has_hl, size=9 if has_hl else 10, align="center" if has_hl else "left", vertical="middle", wrap_text=False, border_hex="93C5FD" if has_hl else "CBD5E1", force_fill=False)
                for c_idx, (_w, _f, al_val, _b) in enumerate(log_specs, start=1):
                    _ensure_cell(ws.cell(row=3, column=c_idx), fill_hex="0369A1", font_color="FFFFFF", bold=True, size=10, align=al_val, vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=True, force_align=True)
                last_data = _find_last_data_row(ws, 8)
                target_rows = max(_EXCEL_PRESERVE_LIST_ROWS + 2, last_data + 50, ws.max_row) if repair_buffer_rows else max(last_data, ws.max_row)
                for r_idx in range(4, target_rows + 1):
                    if ws.row_dimensions[r_idx].height is None:
                        ws.row_dimensions[r_idx].height = 22
                    for c_idx, (_w, f_hex, al_val, is_b) in enumerate(log_specs, start=1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=f_hex, font_color="1E293B", bold=is_b, size=10, align=al_val, vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=True, force_align=True)
            elif r1_a == "送信日時":
                _normalize_list_sheet(
                    ws,
                    "1E3A8A",
                    [
                        (20, "F8FAFC", "left", False),
                        (18, "EFF6FF", "left", True),
                        (20, "F0FDF4", "left", True),
                        (38, "F0F9FF", "left", False),
                        (58, "FFFFFF", "left", False),
                        (14, "FEF9C3", "center", True),
                        (22, "F8FAFC", "left", False),
                        (14, "DCFCE7", "center", True),
                        (26, "FFFDF7", "left", False),
                    ],
                )
            else:
                _normalize_list_sheet(
                    ws,
                    "0369A1",
                    [
                        (20, "FFFFFF", "left", True),
                        (16, "E0F2FE", "center", True),
                        (40, "F8FAFC", "left", False),
                        (58, "FFFFFF", "left", False),
                        (26, "FAF5FF", "center", True),
                        (14, "ECFDF5", "center", True),
                        (20, "F0F9FF", "center", False),
                        (20, "FFF1F2", "center", False),
                    ],
                )
            continue

        # 9. Plan 2: AIプロンプト・詳細設定 / 受信DM・受信リプ返信 / 旧 AIプロンプト_*
        if t_clean in ("aiプロンプト詳細設定", "aiプロンプト・詳細設定", "aiプロンプト詳細", "受信dm受信リプ返信", "受信dm・受信リプ返信", "受信dmリプ返信", "受信自動返信"):
            op_widths = [40, 48, 22, 18, 18, 20, 20, 20, 18, 20, 44]
            for idx, w_val in enumerate(op_widths, start=1):
                _ensure_col_dim(
                    ws,
                    idx,
                    width=w_val,
                    fill_hex="F1F5F9" if idx == 1 else ("FFFFFF" if idx == 2 else "F8FAFC"),
                    font_color="1E293B",
                    bold=(idx == 1),
                    align="right" if (2 <= idx <= 10) else "left",
                    vertical="middle",
                    wrap_text=True,
                    border_hex="CBD5E1",
                )
            last_data = _find_last_data_row(ws, 11)
            cur_ai_hex = "4338CA"
            in_ai_prompt_section = False
            for r_idx in range(1, last_data + 1):
                a_txt = str(ws.cell(row=r_idx, column=1).value or "").strip()
                b_val = ws.cell(row=r_idx, column=2).value
                has_any = any(ws.cell(row=r_idx, column=c).value not in (None, "") for c in range(1, 12))
                if not has_any:
                    continue
                if "クイック移動" in a_txt:
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="E2E8F0", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                    for c_idx in range(2, 12):
                        c_obj = ws.cell(row=r_idx, column=c_idx)
                        has_hl = bool(getattr(c_obj, "hyperlink", None)) or bool(str(c_obj.value or "").strip())
                        _ensure_cell(c_obj, fill_hex="EFF6FF" if has_hl else "F8FAFC", font_color="1D4ED8" if has_hl else "64748B", bold=has_hl, size=9 if has_hl else 10, align="center" if has_hl else "left", vertical="middle", wrap_text=False, border_hex="93C5FD" if has_hl else "CBD5E1", force_fill=False)
                elif a_txt.startswith("▼"):
                    a_low = a_txt.lower()
                    cur_ai_hex = "BE185D" if "引用" in a_low else ("6D28D9" if ("リプライ" in a_low or "リプ" in a_low) else "4338CA")
                    in_ai_prompt_section = False
                    for c_idx in range(1, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="E0E7FF", font_color="1E1B4B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="818CF8", force_fill=False)
                elif a_txt.startswith("【"):
                    a_low = a_txt.lower()
                    in_ai_prompt_section = ("aiプロンプト" in a_low)
                    if "引用" in a_low:
                        cur_ai_hex = "BE185D"
                    elif "リプライ" in a_low or "リプ用" in a_low:
                        cur_ai_hex = "6D28D9"
                    elif "dm用" in a_low:
                        cur_ai_hex = "4338CA"
                    sec_fill = (
                        "9A3412"
                        if "受信dm自動返信" in a_low
                        else (
                            "0369A1"
                            if "受信リプ自動返信" in a_low
                            else (cur_ai_hex if in_ai_prompt_section else ("9F1239" if "自動削除" in a_txt else ("0F766E" if "ターゲット自動選別" in a_txt else ("92400E" if ("スキップ時動作" in a_txt or "AI生成・スキップ" in a_txt) else cur_ai_hex))))
                        )
                    )
                    for c_idx in range(1, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=sec_fill, font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex=sec_fill, force_fill=False)
                elif a_txt in ("設定項目", "自動削除アクション", "ターゲット選別項目", "スキップ・再試行項目", "プロンプト項目"):
                    for c_idx in range(1, 12):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        cur_fc = _rgb_hex6(getattr(getattr(cell, "font", None), "color", None)) or "FFFFFF"
                        _ensure_cell(cell, fill_hex="334155", font_color=cur_fc, bold=True, size=10, align="right" if (c_idx == 2 and a_txt == "設定項目") else "left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                elif a_txt.startswith("※"):
                    for c_idx in range(1, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="FFF1F2" if "時間単位" in a_txt else "FEF9C3", font_color="881337" if "時間単位" in a_txt else "713F12", bold=(c_idx == 1), size=10, align="left", vertical="middle", wrap_text=True, border_hex="FDA4AF" if "時間単位" in a_txt else "FDE047", force_fill=False)
                elif a_txt.startswith("自動削除 "):
                    del_fills = ["FFF1F2", "F8FAFC", "FFE4E6", "CCFBF1", "CCFBF1", "E0F2FE", "FEF3C7", "F8FAFC", "F8FAFC", "F8FAFC", "F8FAFC"]
                    for c_idx in range(1, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=del_fills[c_idx - 1], font_color="0F172A", bold=(c_idx in (1, 3, 4, 5, 6, 7)), size=10, align="right" if (3 <= c_idx <= 7) else "left", vertical="middle", wrap_text=(c_idx in (2, 11)), border_hex="94A3B8", force_fill=False)
                elif in_ai_prompt_section:
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="EFF6FF", font_color="1E293B", bold=True, size=10, align="left", vertical="top", wrap_text=True, border_hex="C4B5FD", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FFFDF7", font_color="0F172A", bold=False, size=10, align="left", vertical="top", wrap_text=True, border_hex="A78BFA", force_fill=False)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="top", wrap_text=True, border_hex="CBD5E1", force_fill=False)
                else:
                    b_str = str(b_val or "").strip()
                    is_num_or_flag = (
                        isinstance(b_val, (int, float))
                        or b_str.startswith(("0=", "1=", "2="))
                        or b_str.replace(".", "", 1).isdigit()
                    )
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="F1F5F9", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="93C5FD", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FFFFFF", font_color="0F172A", bold=True, size=10, align="right" if is_num_or_flag else "left", vertical="middle", wrap_text=(not is_num_or_flag), border_hex="60A5FA", force_fill=False)
                    for c_idx in range(3, 12):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=False)
            continue

        if t_clean.startswith("aiプロンプト"):
            hdr_c = "4338CA" if "dm" in t_clean else ("BE185D" if "引用" in t_clean else "6D28D9")
            _ensure_col_dim(ws, 1, width=34, fill_hex="F8FAFC", font_color="1E293B", bold=True, align="left", vertical="top")
            _ensure_col_dim(ws, 2, width=74, fill_hex="FFFDF7", font_color="0F172A", bold=False, align="left", vertical="top")
            _ensure_col_dim(ws, 3, width=52, fill_hex="F8FAFC", font_color="475569", bold=False, align="left", vertical="top")
            for c_idx in range(1, 4):
                _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align="left", vertical="middle", border_hex="94A3B8", force_fill=True)
            last_data = _find_last_data_row(ws, 3)
            for r_idx in range(2, last_data + 1):
                c1_v = str(ws.cell(row=r_idx, column=1).value or "").strip()
                if not c1_v and not str(ws.cell(row=r_idx, column=2).value or "").strip():
                    continue
                _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="EFF6FF", font_color="1E293B", bold=True, size=10, align="left", vertical="top", border_hex="C4B5FD", force_fill=False)
                _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FFFDF7", font_color="0F172A", bold=False, size=10, align="left", vertical="top", border_hex="A78BFA", force_fill=False)
                _ensure_cell(ws.cell(row=r_idx, column=3), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="top", border_hex="CBD5E1", force_fill=False)
            continue

        # 10. 統合シート (DM / リプライ / 引用リツイート: 案2 縦並び / 旧Plan 1 右側M〜S列) / Plan 2 (*_設定) / 旧 (動作設定*)
        is_combined_p1 = _is_combined_action_sheet(ws)
        has_right_list = _has_right_side_list(ws) if is_combined_p1 else False
        if (
            is_combined_p1
            or t_clean in ("dm設定", "リプライ設定", "リプ設定", "引用rt設定", "引用リツイート設定")
            or t_clean.startswith("動作設定")
            or t_clean in ("設定", "アクション設定", "基本設定")
        ):
            op_widths = [40, 48, 22, 18, 18, 20, 20, 20, 18, 20, 44]
            max_c = 11 if (is_combined_p1 or ws.max_column >= 5 or any(x in t_clean for x in ("dm", "リプライ", "リプ", "引用"))) else max(3, min(ws.max_column, 11))
            for idx, w_val in enumerate(op_widths[:max_c], start=1):
                _ensure_col_dim(
                    ws,
                    idx,
                    width=w_val,
                    fill_hex="F1F5F9" if idx == 1 else ("FFFFFF" if idx == 2 else "F8FAFC"),
                    font_color="1E293B",
                    bold=(idx == 1),
                    align="right" if (2 <= idx <= 10) else "left",
                    vertical="middle",
                    wrap_text=True,
                    border_hex="CBD5E1",
                )
            last_data = _find_last_data_row(ws, max_c)
            banner_hex = "1D4ED8" if "dm" in t_clean else ("6D28D9" if ("リプライ" in t_clean or "リプ" in t_clean) else ("BE185D" if "引用" in t_clean else "1E3A8A"))
            ai_sec_hex = "4338CA" if "dm" in t_clean else ("BE185D" if "引用" in t_clean else "6D28D9")
            fixed_body_hex = "EEF2FF" if "dm" in t_clean else ("FFF1F2" if "引用" in t_clean else "FFFBEB")
            in_ai_prompt_section = False
            vertical_sec = None
            for r_idx in range(1, last_data + 1):
                a_txt = str(ws.cell(row=r_idx, column=1).value or "").strip()
                b_val = ws.cell(row=r_idx, column=2).value
                has_any = any(ws.cell(row=r_idx, column=c).value not in (None, "") for c in range(1, max_c + 1))
                if not has_any and vertical_sec is None:
                    continue
                if "クイック移動" in a_txt:
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="E2E8F0", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                    for c_idx in range(2, max_c + 1):
                        c_obj = ws.cell(row=r_idx, column=c_idx)
                        has_hl = bool(getattr(c_obj, "hyperlink", None)) or bool(str(c_obj.value or "").strip())
                        _ensure_cell(c_obj, fill_hex="EFF6FF" if has_hl else "F8FAFC", font_color="1D4ED8" if has_hl else "64748B", bold=has_hl, size=9 if has_hl else 10, align="center" if has_hl else "left", vertical="middle", wrap_text=False, border_hex="93C5FD" if has_hl else "CBD5E1", force_fill=False)
                elif a_txt.startswith("【"):
                    a_low = a_txt.lower()
                    in_ai_prompt_section = ("aiプロンプト" in a_low)
                    if "検索キーワード" in a_low:
                        vertical_sec = "kw"
                        sec_fill = "047857"
                    elif "リプurl" in a_low or "リプライurl" in a_low:
                        vertical_sec = "reply_url"
                        sec_fill = "1D4ED8"
                    elif "フォローurl" in a_low:
                        vertical_sec = "follow_url"
                        sec_fill = "0E7490"
                    elif "固定文章" in a_low:
                        vertical_sec = "fixed"
                        sec_fill = ai_sec_hex
                    else:
                        vertical_sec = None
                        sec_fill = (
                            "9A3412"
                            if "受信dm自動返信" in a_low
                            else (
                                "0369A1"
                                if "受信リプ自動返信" in a_low
                                else (ai_sec_hex if in_ai_prompt_section else ("9F1239" if "自動削除" in a_txt else ("0F766E" if "ターゲット自動選別" in a_txt else ("312E81" if "検知・ログアウト" in a_txt else ("92400E" if ("スキップ時動作" in a_txt or "AI生成・スキップ" in a_txt) else ("991B1B" if ("凍結" in a_txt or "高度ガード" in a_txt) else banner_hex))))))
                            )
                        )
                    for c_idx in range(1, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=sec_fill, font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex=sec_fill, force_fill=False)
                elif a_txt.startswith("▼"):
                    vertical_sec = None
                    in_ai_prompt_section = False
                    for c_idx in range(1, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="E0E7FF", font_color="1E1B4B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="818CF8", force_fill=False)
                elif a_txt == "固定文章挿入":
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="FEF9C3", font_color="713F12", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="F59E0B", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FEF3C7", font_color="92400E", bold=True, size=10, align="center", vertical="middle", wrap_text=False, border_hex="D97706", force_fill=False)
                    for c_idx in range(3, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="FFFBEB", font_color="78350F", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="FDE68A", force_fill=False)
                elif a_txt in ("設定項目", "自動削除アクション", "ターゲット選別項目", "検知対策項目", "スキップ・再試行項目", "高度ガード項目", "プロンプト項目", "検索キーワード", "リプURL", "フォローURL", "固定文章 (本文)"):
                    hdr_bg = "065F46" if a_txt == "検索キーワード" else ("1E40AF" if a_txt == "リプURL" else ("155E75" if a_txt == "フォローURL" else (ai_sec_hex if a_txt == "固定文章 (本文)" else "334155")))
                    for c_idx in range(1, max_c + 1):
                        cell = ws.cell(row=r_idx, column=c_idx)
                        cur_fc = _rgb_hex6(getattr(getattr(cell, "font", None), "color", None)) or "FFFFFF"
                        _ensure_cell(cell, fill_hex=hdr_bg, font_color=cur_fc, bold=True, size=10, align="right" if ((c_idx == 2 and a_txt == "設定項目") or (c_idx == 2 and a_txt == "検索キーワード")) else "left", vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=False)
                elif a_txt.startswith("※"):
                    for c_idx in range(1, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="FFF1F2" if "時間単位" in a_txt else "FEF9C3", font_color="881337" if "時間単位" in a_txt else "713F12", bold=(c_idx == 1), size=10, align="left", vertical="middle", wrap_text=True, border_hex="FDA4AF" if "時間単位" in a_txt else "FDE047", force_fill=False)
                elif a_txt.startswith("自動削除 "):
                    del_fills = ["FFF1F2", "F8FAFC", "FFE4E6", "CCFBF1", "CCFBF1", "E0F2FE", "FEF3C7", "F8FAFC", "F8FAFC", "F8FAFC", "F8FAFC"]
                    for c_idx in range(1, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex=del_fills[c_idx - 1], font_color="0F172A", bold=(c_idx in (1, 3, 4, 5, 6, 7)), size=10, align="right" if (3 <= c_idx <= 7) else "left", vertical="middle", wrap_text=(c_idx in (2, 11)), border_hex="94A3B8", force_fill=False)
                elif vertical_sec is not None:
                    if not has_any:
                        continue
                    c1_fill = "F0FDF4" if vertical_sec == "kw" else ("F0F9FF" if vertical_sec == "reply_url" else ("F0FDFA" if vertical_sec == "follow_url" else fixed_body_hex))
                    c2_fill = "DCFCE7" if vertical_sec == "kw" else "F8FAFC"
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex=c1_fill, font_color="1E293B", bold=(vertical_sec == "kw"), size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex=c2_fill, font_color="1E293B", bold=(vertical_sec in ("kw", "fixed")), size=10, align="center" if vertical_sec == "kw" else "left", vertical="middle", wrap_text=(vertical_sec != "kw"), border_hex="CBD5E1", force_fill=False)
                    for c_idx in range(3, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=False)
                elif in_ai_prompt_section:
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="EFF6FF", font_color="1E293B", bold=True, size=10, align="left", vertical="top", wrap_text=True, border_hex="C4B5FD", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FFFDF7", font_color="0F172A", bold=False, size=10, align="left", vertical="top", wrap_text=True, border_hex="A78BFA", force_fill=False)
                    for c_idx in range(3, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="top", wrap_text=True, border_hex="CBD5E1", force_fill=False)
                else:
                    b_str = str(b_val or "").strip()
                    is_num_or_flag = (
                        isinstance(b_val, (int, float))
                        or b_str.startswith(("0=", "1=", "2="))
                        or b_str.replace(".", "", 1).isdigit()
                    )
                    _ensure_cell(ws.cell(row=r_idx, column=1), fill_hex="F1F5F9", font_color="1E293B", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="93C5FD", force_fill=False)
                    _ensure_cell(ws.cell(row=r_idx, column=2), fill_hex="FFFFFF", font_color="0F172A", bold=True, size=10, align="right" if is_num_or_flag else "left", vertical="middle", wrap_text=(not is_num_or_flag), border_hex="60A5FA", force_fill=False)
                    for c_idx in range(3, max_c + 1):
                        _ensure_cell(ws.cell(row=r_idx, column=c_idx), fill_hex="F8FAFC", font_color="475569", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="CBD5E1", force_fill=False)

            if is_combined_p1 and has_right_list:
                if "dm" in t_clean:
                    hdr_c, body_f = "047857", "EEF2FF"
                elif "引用" in t_clean:
                    hdr_c, body_f = "BE185D", "FFF1F2"
                else:
                    hdr_c, body_f = "B45309", "FFFBEB"
                _ensure_col_dim(ws, 12, width=3, fill_hex="E2E8F0", font_color="64748B", bold=False, align="center", vertical="middle", wrap_text=False, border_hex="CBD5E1")
                list_col_specs = [
                    (28, "F0FDF4", "left", True),
                    (15, "DCFCE7", "right", True),
                    (40, "F0F9FF", "left", False),
                    (40, "F0FDFA", "left", False),
                    (56, body_f, "left", False),
                    (26, "F8FAFC", "left", True),
                    (32, "F8FAFC", "left", False),
                ]
                for offset, (w_val, f_hex, al_val, is_b) in enumerate(list_col_specs):
                    _ensure_col_dim(ws, 13 + offset, width=w_val, fill_hex=f_hex, font_color="1E293B", bold=is_b, align=al_val, vertical="middle", wrap_text=(offset != 1), border_hex="CBD5E1")
                if ws.row_dimensions[1].height is None:
                    ws.row_dimensions[1].height = 28
                    changed = True
                for c_idx in range(13, 20):
                    _ensure_cell(ws.cell(row=1, column=c_idx), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=11, align="left", vertical="middle", wrap_text=True, border_hex=hdr_c, force_fill=True)
                _ensure_cell(ws.cell(row=2, column=13), fill_hex="FEF9C3", font_color="713F12", bold=True, size=10, align="left", vertical="middle", wrap_text=True, border_hex="F59E0B", force_fill=True, force_align=True)
                _ensure_cell(ws.cell(row=2, column=14), fill_hex="FEF3C7", font_color="92400E", bold=True, size=10, align="center", vertical="middle", wrap_text=False, border_hex="D97706", force_fill=True, force_align=True)
                for c_idx in range(15, 20):
                    _ensure_cell(ws.cell(row=2, column=c_idx), fill_hex="FFFBEB", font_color="78350F", bold=False, size=10, align="left", vertical="middle", wrap_text=True, border_hex="FDE68A", force_fill=True, force_align=True)
                for offset, (_w, _f, al_val, _b) in enumerate(list_col_specs):
                    _ensure_cell(ws.cell(row=4, column=13 + offset), fill_hex=hdr_c, font_color="FFFFFF", bold=True, size=10, align=al_val, vertical="middle", wrap_text=True, border_hex="94A3B8", force_fill=True, force_align=True)
                last_right_data = 5
                for r_idx in range(1, ws.max_row + 1):
                    if any(ws.cell(row=r_idx, column=c).value not in (None, "") for c in range(13, 20)):
                        last_right_data = r_idx
                target_right_rows = max(_EXCEL_PRESERVE_LIST_ROWS + 4, last_right_data + 54, ws.max_row) if repair_buffer_rows else max(last_right_data, ws.max_row)
                for r_idx in range(5, target_right_rows + 1):
                    if ws.row_dimensions[r_idx].height is None:
                        ws.row_dimensions[r_idx].height = 22
                        changed = True
                    for offset, (_w, f_hex, al_val, is_b) in enumerate(list_col_specs):
                        _ensure_cell(ws.cell(row=r_idx, column=13 + offset), fill_hex=f_hex, font_color="1E293B", bold=is_b, size=10, align=al_val, vertical="middle", wrap_text=(offset != 1), border_hex="CBD5E1", force_fill=True, force_align=True)
                max_gutter_row = max(last_data, target_right_rows)
                for r_idx in range(1, max_gutter_row + 1):
                    _ensure_cell(ws.cell(row=r_idx, column=12), fill_hex="E2E8F0", font_color="64748B", bold=False, size=10, align="center", vertical="middle", wrap_text=False, border_hex="CBD5E1", force_fill=True, force_align=True)
            continue

        # 11. その他シート (フォントのみ Meiryo UI 10pt に保護)
        for r_idx in range(1, ws.max_row + 1):
            for c_idx in range(1, min(ws.max_column, 12) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                if cell.value is None or str(cell.value).strip() == "":
                    continue
                cf = getattr(cell, "font", None)
                cf_name = str(getattr(cf, "name", "") or "").strip()
                if cf is None or not cf_name or cf_name.lower() in _BAD_FALLBACK_FONTS:
                    cur_sz = getattr(cf, "size", None)
                    cell.font = _get_font(size=(10 if (cur_sz is None or cur_sz == 11) else cur_sz), bold=bool(getattr(cf, "bold", False)), color=_rgb_hex6(getattr(cf, "color", None)) or "1E293B")
                    changed = True

    return changed


def normalize_excel_file_styles(excel_path: str, repair_buffer_rows: bool = True) -> bool:
    """指定Excelファイルのフォント・背景色・枠線をチェックし、崩れがあれば安全に上書き修復する"""
    if not excel_path or not os.path.isfile(excel_path):
        return False
    wb = None
    try:
        wb = openpyxl.load_workbook(excel_path)
        did_fix = normalize_workbook_styles(wb, repair_buffer_rows=repair_buffer_rows)
        if did_fix:
            wb.save(excel_path)
        return did_fix
    except PermissionError:
        return False
    except Exception:
        return False
    finally:
        try:
            if wb is not None:
                wb.close()
        except Exception:
            pass


class ConfigManager:
    def __init__(self, account_config_path: str = "", target_list_path: str = "", base_dir: str = ""):
        # 1引数のみでディレクトリが渡された場合、または空引数に対応 (例: ConfigManager(self.base_dir))
        if account_config_path and os.path.isdir(account_config_path):
            base_dir = account_config_path
            account_config_path = ""

        if not base_dir:
            if account_config_path and os.path.isfile(account_config_path):
                base_dir = os.path.dirname(os.path.abspath(account_config_path))
            else:
                if getattr(sys, 'frozen', False):
                    base_dir = os.path.dirname(sys.executable)
                else:
                    env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
                    d = os.path.dirname(os.path.abspath(__file__))
                    base_dir = os.path.normpath(env_dir) if (env_dir and os.path.isdir(env_dir)) else (os.path.dirname(d) if os.path.basename(d) in ("_app", "python") else d)

        self.base_dir = base_dir
        self.account_config_path = account_config_path or os.path.join(self.base_dir, "アカウント情報.xlsx")
        self.target_list_path = target_list_path or os.path.join(self.base_dir, "アカウント名.xlsx")

    def get_target_path_for_account(self, account_id: str) -> str:
        """アカウント情報に登録されているアカウント名に応じた個別Excelファイル (例: reghv6.xlsx) を最優先で取得"""
        clean_id = normalize_screen_name(account_id)
        raw_clean = str(account_id).strip().lstrip("@")

        # 1. フォルダ内の大文字小文字・全角半角・@を吸収した完全スキャン探索 (最優先)
        if os.path.exists(self.base_dir):
            try:
                for fname in os.listdir(self.base_dir):
                    if fname.lower().endswith(".xlsx") and not fname.startswith("~$") and fname != "アカウント情報.xlsx":
                        stem = os.path.splitext(fname)[0].lstrip("@").strip().lower()
                        # アカウント名そのもの (例: reghv6.xlsx, Reghv6.xlsx, @reghv6.xlsx)
                        if clean_id and stem == clean_id.lower():
                            return os.path.join(self.base_dir, fname)
                        if raw_clean and stem == raw_clean.lower():
                            return os.path.join(self.base_dir, fname)
                        # 接頭辞付き (例: アカウント名_reghv6.xlsx, アカウント_reghv6.xlsx, target_reghv6.xlsx)
                        for prefix in ["アカウント名_", "アカウント_", "target_", "targets_"]:
                            if clean_id and stem == f"{prefix}{clean_id.lower()}":
                                return os.path.join(self.base_dir, fname)
            except Exception:
                pass

        # 2. 定番パス候補
        candidates = []
        if clean_id:
            candidates.extend([
                os.path.join(self.base_dir, f"{clean_id}.xlsx"),
                os.path.join(self.base_dir, f"@{clean_id}.xlsx"),
                os.path.join(self.base_dir, f"アカウント名_{clean_id}.xlsx"),
                os.path.join(self.base_dir, f"アカウント_{clean_id}.xlsx"),
                os.path.join(self.base_dir, f"{clean_id}_targets.xlsx"),
            ])
        if raw_clean and raw_clean != clean_id:
            candidates.append(os.path.join(self.base_dir, f"{raw_clean}.xlsx"))
            candidates.append(os.path.join(self.base_dir, f"@{raw_clean}.xlsx"))

        # アカウント固有ファイルが存在すればそれを即時返却
        for p in candidates:
            if p and os.path.exists(p):
                return p

        # もしアカウント専用Excel ({clean_id}.xlsx) が存在せず、テンプレート (アカウント名.xlsx等) が存在する場合は自動複製して返却
        if clean_id and clean_id != "アカウント名":
            target_account_file = os.path.join(self.base_dir, f"{clean_id}.xlsx")
            template_candidates = [
                os.path.join(self.base_dir, "アカウント名.xlsx"),
                self.target_list_path,
                os.path.join(self.base_dir, "アカウント名情報.xlsx"),
                os.path.join(self.base_dir, "ターゲット.xlsx"),
                os.path.join(self.base_dir, "ターゲットリスト.xlsx")
            ]
            for tmpl in template_candidates:
                if tmpl and os.path.exists(tmpl):
                    try:
                        import shutil
                        shutil.copy2(tmpl, target_account_file)
                        return target_account_file
                    except Exception:
                        pass

        candidates.extend([
            self.target_list_path,
            os.path.join(self.base_dir, "アカウント名.xlsx"),
            os.path.join(self.base_dir, "アカウント名情報.xlsx"),
            os.path.join(self.base_dir, "ターゲット.xlsx"),
            os.path.join(self.base_dir, "ターゲットリスト.xlsx"),
            os.path.join(self.base_dir, "targets.xlsx"),
        ])
        for p in candidates:
            if p and os.path.exists(p):
                return p
        return self.target_list_path

    def _safe_load_workbook(self, file_path: str, read_only: bool = True):
        """
        Excelファイルが別プロセスで開かれていても安全に読み取る機構
        PermissionError 発生時は一時フォルダに複製してロード
        """
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"ファイルが見つかりません: {file_path}")

        for attempt in range(3):
            try:
                return openpyxl.load_workbook(file_path, data_only=True, read_only=read_only)
            except PermissionError:
                time.sleep(0.5)
                continue
            except Exception:
                break

        # ロック中のためテンポラリにコピーして読み取り
        temp_dir = tempfile.gettempdir()
        temp_file = os.path.join(temp_dir, f"temp_{os.path.basename(file_path)}")
        shutil.copy2(file_path, temp_file)
        return openpyxl.load_workbook(temp_file, data_only=True, read_only=read_only)

    def _collect_managed_excel_paths(self) -> list[str]:
        paths = []
        seen = set()

        def _add(p: str):
            if p and os.path.isfile(p):
                norm = os.path.normcase(os.path.abspath(p))
                if norm not in seen:
                    seen.add(norm)
                    paths.append(os.path.abspath(p))

        _add(self.account_config_path)
        try:
            if os.path.isfile(self.account_config_path):
                accs = self.load_accounts()
                for a in accs or []:
                    if not isinstance(a, dict):
                        continue
                    raw_id = ""
                    for k, val in a.items():
                        if k and val is not None and str(val).strip() != "":
                            kc = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                            if any(kw in kc for kw in ("アカウントid", "アカウント名", "ユーザー名", "id")):
                                raw_id = str(val).strip()
                                break
                    cid = normalize_screen_name(raw_id)
                    if cid and not is_placeholder_target(cid):
                        _add(self.get_target_path_for_account(cid))
        except Exception:
            pass
        _add(self.target_list_path)
        return paths

    def compute_account_excel_fingerprint(self, account_id: str, target_path_override: str = None) -> str:
        """アカウント設定＋専用Excelの現在内容指紋（切り抜き・削除・移動・ログ削除の検出用）"""
        t_path = target_path_override or self.get_target_path_for_account(account_id)
        acc_dig = compute_excel_file_content_digest(self.account_config_path)
        tgt_dig = compute_excel_file_content_digest(t_path)
        raw = f"acc:{acc_dig}|tgt:{tgt_dig}"
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()

    def compute_global_excel_fingerprint(self) -> str:
        """管理下すべてのExcelファイルの現在内容指紋"""
        parts = []
        for p in sorted(self._collect_managed_excel_paths(), key=lambda x: os.path.basename(x).lower()):
            parts.append([os.path.basename(p).lower(), compute_excel_file_content_digest(p)])
        raw = json.dumps(parts, ensure_ascii=False, separators=(",", ":"))
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()

    def repair_all_excel_styles_if_needed(self) -> int:
        """管理下すべてのExcelのフォント(Meiryo UI 10pt)・背景色・枠線を安全点検・修復"""
        fixed_cnt = 0
        for p in self._collect_managed_excel_paths():
            try:
                if normalize_excel_file_styles(p, repair_buffer_rows=True):
                    fixed_cnt += 1
            except Exception:
                pass
        return fixed_cnt

    def load_accounts(self) -> list[dict]:
        """「アカウント情報.xlsx」のシートからアカウント設定を読込"""
        wb = self._safe_load_workbook(self.account_config_path, read_only=True)
        # シート名探索（「X04_アカウント設定」または最初のシート）
        target_sheet_name = None
        for name in wb.sheetnames:
            if "アカウント設定" in name or "X04" in name:
                target_sheet_name = name
                break
        sheet = wb[target_sheet_name] if target_sheet_name else wb.active

        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            return []

        headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
        accounts = []

        ignore_ids = ["モード", "モード名", "モード名称", "番号", "1", "2", "3", "4", "5", "※備考", "※使い方", "※複数指定の例"]

        for row in rows[1:]:
            if not any(row):
                continue
            data = {}
            for h, val in zip(headers, row):
                data[h] = val

            raw_id = ""
            for k, val in data.items():
                if not k or val is None or str(val).strip() == "":
                    continue
                k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                if any(m in k_clean for m in ["アカウントid", "アカウント名", "ユーザー名", "アカウント", "id"]):
                    raw_id = str(val).strip()
                    break

            if not raw_id:
                continue

            # 下部に追加されたモード説明行・注記行をアカウントとして誤認識しないよう確実にスキップ
            raw_id_clean = raw_id.replace(" ", "").replace("　", "").lower()
            if raw_id_clean in ignore_ids:
                continue
            if raw_id.startswith("【") or raw_id.startswith("※") or raw_id.startswith("(") or raw_id.startswith("（"):
                continue
            if any(term in raw_id for term in ["モード設定", "モード一覧", "設定説明", "入力例", "対象取得モード"]):
                continue

            accounts.append(data)

        wb.close()
        return accounts

    def load_max_concurrent(self) -> int:
        """アカウント情報.xlsx の「窓数」シート (または互換シート) から指定窓数 (1~20) を取得"""
        try:
            wb = self._safe_load_workbook(self.account_config_path, read_only=True)
            for sname in ["窓数", "窓数設定", "モード", "モード設定", "実行モード"]:
                if sname in wb.sheetnames:
                    sheet = wb[sname]
                    rows = list(sheet.iter_rows(values_only=True))
                    if rows:
                        headers = [str(c or "").strip().lower() for c in rows[0]]
                        win_col = None
                        for i, h in enumerate(headers):
                            if any(k in h for k in ["窓数", "窓", "最大同時", "同時", "並列", "concurrent", "slot"]):
                                win_col = i
                                break
                        if win_col is not None:
                            for r in rows[1:]:
                                if r and len(r) > win_col and r[win_col] is not None:
                                    try:
                                        val = int(float(str(r[win_col]).strip()))
                                        if 1 <= val <= 20:
                                            wb.close()
                                            return val
                                    except Exception:
                                        pass
                        # 「窓数」シートでヘッダー名が自由入力の場合でも先頭列の1〜20数値をフォールバック取得
                        if sname in ["窓数", "窓数設定"]:
                            for r in rows:
                                if r and len(r) > 0 and r[0] is not None:
                                    try:
                                        val = int(float(str(r[0]).strip()))
                                        if 1 <= val <= 20:
                                            wb.close()
                                            return val
                                    except Exception:
                                        pass
            for sname in wb.sheetnames:
                sheet = wb[sname]
                rows = list(sheet.iter_rows(values_only=True))
                if rows:
                    headers = [str(c or "").strip().lower() for c in rows[0]]
                    for i, h in enumerate(headers):
                        if any(k in h for k in ["窓数", "最大同時ブラウザ数", "同時ブラウザ数", "最大同時", "同時実行数", "max_concurrent"]):
                            for r in rows[1:]:
                                if r and len(r) > i and r[i] is not None:
                                    try:
                                        val = int(float(str(r[i]).strip()))
                                        if 1 <= val <= 20:
                                            wb.close()
                                            return val
                                    except Exception:
                                        pass
            wb.close()
        except Exception:
            pass
        return 1

    def load_account_settings(self, account_id: str, target_path_override: str = None, fallback_acc: dict = None) -> dict:
        """
        アカウント名.xlsx の「動作設定DM」「動作設定リプライ」「動作設定引用リツイート」（または旧「動作設定」シート）から
        全体・アクション別の動作パラメータ、自動削除、ターゲット選別、検知対策、スキップ設定、高度ガード設定を読込。
        """
        target_path = target_path_override or self.get_target_path_for_account(account_id)
        fallback = fallback_acc or {}

        res = {
            "target_mode": "",
            "target_min_sec": 60.0,
            "target_max_sec": 150.0,
            "scroll_limit": 15,
            "target_count": 15,
            "reply_url_loop_limit": 0,
            "reply_parent_hop_limit": 15,
            "ai_engine": "duckai",
            "ai_model": "",
            "ai_fallback_models": "",
            "ai_dedicated_window": True,
            "ai_api_key": "",
            "ai_prompt": "",
            "block_media": "2",
            "dm_passcode": "",
            "active_hours": "",
            "memo": "",
            "fixed_daily_max": 0,
            "ai_daily_max": 0,
            "common_sheet_found": False,
            "actions": {
                "dm": {"enabled": True, "mode": "検索,URLリスト（リプライ）,URLリスト（フォロー）", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 3, "max_batch": 8, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "like": {"enabled": False, "mode": "検索,HOMEおすすめ", "min_interval": 30.0, "max_interval": 90.0, "min_batch": 5, "max_batch": 10, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "follow": {"enabled": False, "mode": "検索,URLリスト（フォロー）", "min_interval": 60.0, "max_interval": 180.0, "min_batch": 3, "max_batch": 7, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "reply": {"enabled": False, "mode": "検索,URLリスト（リプライ）", "min_interval": 180.0, "max_interval": 600.0, "min_batch": 2, "max_batch": 5, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "quote": {"enabled": False, "mode": "話題の検索,トレンド", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 1, "max_batch": 3, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "reply_ai": {"enabled": False, "mode": "検索,HOMEおすすめ,トレンド", "min_interval": 180.0, "max_interval": 600.0, "min_batch": 2, "max_batch": 5, "ai_gen": True, "like_enabled": False, "follow_enabled": False},
                "quote_ai": {"enabled": False, "mode": "ニュース,トレンド", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 1, "max_batch": 3, "ai_gen": True, "like_enabled": False, "follow_enabled": False},
            },
            "auto_delete": _default_auto_delete_settings(),
            "target_filter": _default_target_filter_settings(),
            "anti_detection": _default_anti_detection_settings(),
            "skip_behavior": _default_skip_behavior_settings(),
            "safety_guard": _default_safety_guard_settings(),
            "incoming_reply": _default_incoming_reply_settings("dm"),
            "ai_output_ng_words": [],
            "per_action": {},
        }

        # 1. fallback_acc から初期ロード (互換性)
        if fallback:
            for k, v in fallback.items():
                if not k or v is None or str(v).strip() == "": continue
                kc = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                if any(m in kc for m in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "暗号化dm", "dmpin", "dmpasscode", "passcode"]):
                    raw_p = str(v).strip()
                    res["dm_passcode"] = raw_p[:-2] if raw_p.endswith(".0") and raw_p[:-2].isdigit() else raw_p
                    continue
                if "取得モード" in kc or "対象取得モード" in kc or "モード" in kc:
                    res["target_mode"] = str(v).strip()
                elif "スクロール" in kc:
                    try: res["scroll_limit"] = int(float(str(v).strip()))
                    except: pass
                elif any(m in kc for m in ["ターゲット件数", "ターゲット数", "読み込み件数", "読込件数"]):
                    try: res["target_count"] = int(float(str(v).strip()))
                    except: pass
                elif "ホップ上限" in kc or "parenthop" in kc:
                    try: res["reply_parent_hop_limit"] = max(0, int(float(str(v).strip())))
                    except: pass
                elif "url巡回上限" in kc or "巡回上限" in kc or "urllooplimit" in kc:
                    try: res["reply_url_loop_limit"] = max(0, int(float(str(v).strip())))
                    except: pass
                elif "aiエンジン" in kc:
                    res["ai_engine"] = str(v).strip()
                elif "aiモデル" in kc or kc in ["モデル", "モデル名", "aimodel", "model"]:
                    res["ai_model"] = str(v).strip()
                elif (
                    any(m in kc for m in ["aiフォールバック", "フォールバック候補", "予備ai", "予備モデル", "切替ai", "aifallback"])
                    or (("フォールバック" in kc or "fallback" in kc) and "失敗" not in kc and "スキップ" not in kc)
                ):
                    res["ai_fallback_models"] = str(v).strip()
                elif any(m in kc for m in ["メディア", "通信軽量化", "ブロック方式"]):
                    res["block_media"] = normalize_media_block_mode(v, default="2")
                elif any(m in kc for m in ["稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours", "activehour"]) or ("投稿時間" in kc and "最大投稿数" not in kc):
                    res["active_hours"] = str(v).strip()
                s_on = str(v).strip().lower() in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                if "命令実行dm" in kc or kc == "dm": res["actions"]["dm"]["enabled"] = s_on
                elif "命令実行いいね" in kc or kc == "いいね": res["actions"]["like"]["enabled"] = s_on
                elif "命令実行フォロー" in kc or kc == "フォロー": res["actions"]["follow"]["enabled"] = s_on
                elif "命令実行リプライ" in kc: res["actions"]["reply"]["enabled"] = s_on
                elif "命令実行引用" in kc: res["actions"]["quote"]["enabled"] = s_on
                elif "リプライai生成" in kc: res["actions"]["reply_ai"]["enabled"] = s_on
                elif "引用リツイートai生成" in kc: res["actions"]["quote_ai"]["enabled"] = s_on

        def _make_domain_cfg(domain_key: str) -> dict:
            base_act = res["actions"].get(domain_key, {})
            return {
                "enabled": bool(base_act.get("enabled", domain_key == "dm")),
                "mode": str(base_act.get("mode") or res["target_mode"] or "検索"),
                "min_interval": float(base_act.get("min_interval", 300.0)),
                "max_interval": float(base_act.get("max_interval", 900.0)),
                "min_batch": int(base_act.get("min_batch", 3)),
                "max_batch": int(base_act.get("max_batch", 8)),
                "ai_gen": bool(base_act.get("ai_gen", False)),
                "like_enabled": bool(base_act.get("like_enabled", False)),
                "follow_enabled": bool(base_act.get("follow_enabled", False)),
                "target_mode": str(res["target_mode"] or ""),
                "target_min_sec": float(res["target_min_sec"]),
                "target_max_sec": float(res["target_max_sec"]),
                "scroll_limit": int(res["scroll_limit"]),
                "target_count": int(res["target_count"]),
                "reply_url_loop_limit": int(res["reply_url_loop_limit"]),
                "reply_parent_hop_limit": int(res["reply_parent_hop_limit"]),
                "ai_engine": str(res["ai_engine"]),
                "ai_model": str(res["ai_model"]),
                "ai_fallback_models": str(res["ai_fallback_models"]),
                "ai_dedicated_window": bool(res["ai_dedicated_window"]),
                "ai_api_key": str(res["ai_api_key"]),
                "ai_prompt": str(res["ai_prompt"]),
                "block_media": str(res["block_media"]),
                "dm_passcode": str(res["dm_passcode"]),
                "active_hours": str(res["active_hours"]),
                "memo": str(res.get("memo") or ""),
                "fixed_daily_max": int(res.get("fixed_daily_max", 0) or 0),
                "ai_daily_max": int(res.get("ai_daily_max", 0) or 0),
                "auto_delete": copy.deepcopy(res["auto_delete"]),
                "target_filter": copy.deepcopy(res["target_filter"]),
                "anti_detection": copy.deepcopy(res["anti_detection"]),
                "skip_behavior": copy.deepcopy(res["skip_behavior"]),
                "safety_guard": copy.deepcopy(res["safety_guard"]),
                "incoming_reply": _default_incoming_reply_settings(domain_key),
            }

        def _finalize_anti_det_and_sub_cfgs(cfg_obj: dict):
            ad_res = cfg_obj["anti_detection"]
            su_b = ad_res.get("startup_warmup")
            wu_b = ad_res.get("wait_warmup")
            if su_b is not None or wu_b is not None:
                cur_wm = str(ad_res.get("warmup_mode") or "always").strip().lower()
                eff_su = su_b if su_b is not None else (cur_wm in ("always", "startup_only", ""))
                eff_wu = wu_b if wu_b is not None else (cur_wm in ("always", "wait_only", ""))
                if eff_su and eff_wu:
                    ad_res["warmup_mode"] = "always"
                elif eff_su and not eff_wu:
                    ad_res["warmup_mode"] = "startup_only"
                elif not eff_su and eff_wu:
                    ad_res["warmup_mode"] = "wait_only"
                else:
                    ad_res["warmup_mode"] = "off"
                ad_res["startup_warmup"] = eff_su
                ad_res["wait_warmup"] = eff_wu
            elif ad_res.get("warmup_mode"):
                wm = ad_res["warmup_mode"]
                ad_res["startup_warmup"] = wm in ("always", "startup_only")
                ad_res["wait_warmup"] = wm in ("always", "wait_only")
            else:
                ad_res["startup_warmup"] = True
                ad_res["wait_warmup"] = True
                ad_res["warmup_mode"] = "always"

            sb_res = cfg_obj["skip_behavior"]
            sb_res["retry_same_ai_count"] = max(1, int(sb_res.get("retry_same_ai_count", 3) or 1))
            sb_res["skip_wait_min_minutes"] = max(0.0, float(sb_res.get("skip_wait_min_minutes", 0.0) or 0.0))
            sb_res["skip_wait_max_minutes"] = max(0.0, float(sb_res.get("skip_wait_max_minutes", 0.0) or 0.0))
            if sb_res["skip_wait_min_minutes"] > sb_res["skip_wait_max_minutes"]:
                sb_res["skip_wait_min_minutes"], sb_res["skip_wait_max_minutes"] = (
                    sb_res["skip_wait_max_minutes"],
                    sb_res["skip_wait_min_minutes"],
                )
            sg_res = cfg_obj["safety_guard"]
            sg_res["rate_limit_cooldown_hours"] = max(0.0, float(sg_res.get("rate_limit_cooldown_hours", 12.0) or 0.0))
            sg_res["shadowban_cooldown_days"] = max(0.0, float(sg_res.get("shadowban_cooldown_days", 7.0) if sg_res.get("shadowban_cooldown_days") is not None else 7.0))
            if isinstance(cfg_obj.get("incoming_reply"), dict):
                ir_res = cfg_obj["incoming_reply"]
                ir_res["fixed_daily_max"] = max(0, int(ir_res.get("fixed_daily_max", 0) or 0))
                ir_res["ai_daily_max"] = max(0, int(ir_res.get("ai_daily_max", 0) or 0))
                ir_res["max_per_run"] = max(1, int(ir_res.get("max_per_run", 3) or 1))
                ir_res["min_interval"] = max(0.0, float(ir_res.get("min_interval", 30.0) or 0.0))
                ir_res["max_interval"] = max(0.0, float(ir_res.get("max_interval", 90.0) or 0.0))
                if ir_res["min_interval"] > ir_res["max_interval"]:
                    ir_res["min_interval"], ir_res["max_interval"] = ir_res["max_interval"], ir_res["min_interval"]

        def _parse_operation_sheet(op_sheet, target_cfg: dict, is_split_sheet: bool = False, domain_key: str = "", rows_override: list = None) -> dict:
            flags = {
                "found_auto_delete_section": False,
                "found_target_filter_section": False,
                "found_anti_detection_section": False,
                "found_startup_warmup_row": False,
                "found_wait_warmup_row": False,
                "found_skip_behavior_section": False,
                "found_skip_retry_enabled_row": False,
                "found_skip_retry_count_row": False,
                "found_skip_wait_min_row": False,
                "found_skip_wait_max_row": False,
                "found_skip_db_row": False,
                "found_skip_ng_check_row": False,
                "found_safety_guard_section": False,
                "found_sg_rate_stop_row": False,
                "found_sg_cooldown_row": False,
                "found_sg_organic_row": False,
                "found_sg_dup_row": False,
                "found_sg_shadowban_check_row": False,
                "found_sg_shadowban_days_row": False,
                "found_sg_shadowban_appeal_row": False,
            }
            rows = list(rows_override) if rows_override is not None else list(op_sheet.iter_rows(values_only=True))
            col_map = None
            auto_del_col_map = None
            in_ai_prompt_section = False
            in_ai_ng_section = False
            in_incoming_reply_section = False
            in_vertical_list_section = False
            for r in rows:
                if not r or not any(r):
                    continue
                col0 = str(r[0] or "").strip()
                col0_clean = col0.replace(" ", "").replace("　", "").replace("_", "").lower()

                if col0.startswith("【"):
                    if "aiプロンプト" in col0_clean:
                        in_ai_prompt_section = True
                        in_ai_ng_section = False
                        in_incoming_reply_section = False
                        in_vertical_list_section = False
                        continue
                    if "ai出力ng語句" in col0_clean:
                        in_ai_ng_section = True
                        in_ai_prompt_section = False
                        in_incoming_reply_section = False
                        in_vertical_list_section = False
                        continue
                    if "受信dm自動返信" in col0_clean or "受信リプ自動返信" in col0_clean:
                        in_incoming_reply_section = True
                        in_ai_prompt_section = False
                        in_ai_ng_section = False
                        in_vertical_list_section = False
                        continue
                    if any(k in col0_clean for k in ("検索キーワード", "リプurl", "フォローurl", "固定文章")):
                        in_vertical_list_section = True
                        in_ai_prompt_section = False
                        in_ai_ng_section = False
                        in_incoming_reply_section = False
                        continue
                    in_ai_prompt_section = False
                    in_ai_ng_section = False
                    in_incoming_reply_section = False
                    in_vertical_list_section = False

                if in_ai_prompt_section or in_ai_ng_section or in_vertical_list_section:
                    continue
                if not col0:
                    continue

                if in_incoming_reply_section:
                    if col0.startswith("※") or col0.startswith("【") or col0.startswith("▼") or col0.startswith("──") or col0_clean in ("設定項目", "受信返信項目", "項目"):
                        continue
                    ir_cfg = target_cfg.setdefault("incoming_reply", _default_incoming_reply_settings(domain_key or "dm"))
                    if len(r) > 1 and r[1] is not None and str(r[1]).strip() != "":
                        val1 = str(r[1]).strip()
                        if any(m in col0_clean for m in ("受信dm自動返信", "受信リプ自動返信")):
                            parsed_ir_en = normalize_tri_state_bool(val1)
                            if parsed_ir_en is not None:
                                ir_cfg["enabled"] = parsed_ir_en
                        elif "受信返信メモ" in col0_clean or col0_clean == "メモ":
                            ir_cfg["memo"] = val1
                        elif "受信返信ai生成" in col0_clean or col0_clean.startswith("ai生成"):
                            parsed_ir_ai = normalize_tri_state_bool(val1)
                            if parsed_ir_ai is not None:
                                ir_cfg["ai_gen"] = parsed_ir_ai
                        elif "固定1日最大" in col0_clean or ("固定" in col0_clean and "最大投稿数" in col0_clean):
                            ir_cfg["fixed_daily_max"] = _parse_int_limit(val1, 0)
                        elif "ai1日最大" in col0_clean or ("ai" in col0_clean and "最大投稿数" in col0_clean):
                            ir_cfg["ai_daily_max"] = _parse_int_limit(val1, 0)
                        elif "1回最大返信件数" in col0_clean or "最大返信件数" in col0_clean:
                            ir_cfg["max_per_run"] = max(1, _parse_int_limit(val1, 3))
                        elif "実行間隔最小" in col0_clean or "間隔最小" in col0_clean or "間隔最短" in col0_clean:
                            try:
                                ir_cfg["min_interval"] = max(0.0, float(val1.translate(_FULLWIDTH_TRANS)))
                            except Exception:
                                pass
                        elif "実行間隔最大" in col0_clean or "間隔最大" in col0_clean or "間隔最長" in col0_clean:
                            try:
                                ir_cfg["max_interval"] = max(0.0, float(val1.translate(_FULLWIDTH_TRANS)))
                            except Exception:
                                pass
                        elif "連動いいね" in col0_clean or col0_clean.startswith("いいね"):
                            parsed_ir_lk = normalize_tri_state_bool(val1)
                            if parsed_ir_lk is not None:
                                ir_cfg["like_enabled"] = parsed_ir_lk
                        elif "連動フォロー" in col0_clean or col0_clean.startswith("フォロー"):
                            parsed_ir_fl = normalize_tri_state_bool(val1)
                            if parsed_ir_fl is not None:
                                ir_cfg["follow_enabled"] = parsed_ir_fl
                        elif "固定文章モード" in col0_clean:
                            ir_cfg["fixed_text_mode"] = "random" if ("ランダム" in val1 or "random" in val1.lower()) else "sequential"
                        elif "固定文章リスト" in col0_clean:
                            ir_cfg["fixed_texts"] = _split_fixed_text_blocks(val1)
                        elif "ai役割" in col0_clean:
                            ir_cfg["ai_role"] = val1
                        elif "ai指示" in col0_clean:
                            ir_cfg["ai_instruction"] = val1
                        elif "ai出力ルール" in col0_clean:
                            ir_cfg["ai_output_rule"] = val1
                    continue

                if "自動削除" in col0 or "自動解除" in col0:
                    flags["found_auto_delete_section"] = True
                if "ターゲット選別" in col0 or "狙いたいターゲット" in col0 or "高速ngワード" in col0:
                    flags["found_target_filter_section"] = True
                if any(m in col0 for m in ["検知・ログアウト対策", "検知対策項目", "同時稼働ガード", "ウォームアップ"]):
                    flags["found_anti_detection_section"] = True
                if any(m in col0_clean for m in ["スキップ時動作設定", "スキップ・再試行項目", "同一ai再試行", "ai失敗時リトライ", "失敗時リトライ", "スキップ時待機", "スキップ時db", "ai出力ng語句チェック", "ai出力ngチェック"]):
                    flags["found_skip_behavior_section"] = True
                if any(m in col0_clean for m in ["高度凍結回避", "凍結・スパム判定回避", "429検知", "レート制限即停止", "寄り道行動", "文面重複", "シャドウバン", "復旧要請"]):
                    flags["found_safety_guard_section"] = True

                # 注記・セクション見出し・グループ見出し行はスキップ
                if col0.startswith("※") or col0.startswith("【") or col0.startswith("▼") or col0.startswith("──"):
                    continue

                if col0_clean in ["自動削除アクション", "自動削除", "削除アクション", "自動解除アクション", "autodelete", "autodeleteaction"]:
                    flags["found_auto_delete_section"] = True
                    auto_del_col_map = {}
                    for idx, h_cell in enumerate(r):
                        h_clean = str(h_cell or "").replace(" ", "").replace("　", "").replace("_", "").lower()
                        if any(k in h_clean for k in ["件数", "上限", "perrun", "maxper"]):
                            auto_del_col_map["max_per_run"] = idx
                        elif any(k in h_clean for k in ["単位", "unit"]):
                            auto_del_col_map["unit"] = idx
                        elif any(k in h_clean for k in ["最小", "最短", "mindelay"]):
                            auto_del_col_map["min_delay"] = idx
                        elif any(k in h_clean for k in ["最大", "最長", "maxdelay"]):
                            auto_del_col_map["max_delay"] = idx
                        elif idx > 0 and any(k in h_clean for k in ["自動削除", "自動解除", "on/off", "enabled", "実行", "有効"]):
                            auto_del_col_map["enabled"] = idx
                    continue

                if col0_clean in ["アクション名", "アクション", "action", "actionname"]:
                    col_map = {}
                    for idx, h_cell in enumerate(r):
                        h_clean = str(h_cell or "").replace(" ", "").replace("　", "").replace("_", "").lower()
                        if "モード" in h_clean or "mode" in h_clean:
                            col_map["mode"] = idx
                        elif "命令実行" in h_clean or "実行(" in h_clean or h_clean == "実行" or "enabled" in h_clean:
                            col_map["enabled"] = idx
                        elif "実行間隔最短" in h_clean or "間隔最短" in h_clean or "mininterval" in h_clean:
                            col_map["min_interval"] = idx
                        elif "実行間隔最長" in h_clean or "間隔最長" in h_clean or "maxinterval" in h_clean:
                            col_map["max_interval"] = idx
                        elif "連続処理件数最小" in h_clean or "最小数" in h_clean or "minbatch" in h_clean:
                            col_map["min_batch"] = idx
                        elif "連続処理件数最大" in h_clean or "最大数" in h_clean or "maxbatch" in h_clean:
                            col_map["max_batch"] = idx
                        elif "ai生成" in h_clean or "aigen" in h_clean:
                            col_map["ai_gen"] = idx
                        elif "いいね" in h_clean or "like" in h_clean:
                            col_map["like_enabled"] = idx
                        elif "フォロー" in h_clean or "follow" in h_clean:
                            col_map["follow_enabled"] = idx
                    continue

                is_auto_delete_row = any(m in col0_clean for m in [
                    "自動削除", "自動解除", "フォロー解除", "いいね解除", "リプライ削除", "引用リツイート削除", "引用rt削除"
                ])

                if not is_auto_delete_row and len(r) > 1 and r[1] is not None and str(r[1]).strip() != "":
                    val1 = str(r[1]).strip()
                    if is_split_sheet and (col0_clean.startswith("命令実行") or col0_clean in ("命令実行", "実行", "実行on/off")):
                        parsed_en = normalize_tri_state_bool(val1)
                        if parsed_en is not None:
                            target_cfg["enabled"] = parsed_en
                        continue
                    elif is_split_sheet and ("実行モード" in col0_clean or "対象取得モード" in col0_clean or col0_clean == "モード"):
                        target_cfg["mode"] = val1
                        target_cfg["target_mode"] = val1
                        continue
                    elif is_split_sheet and col0_clean.startswith("ai生成"):
                        parsed_ai = normalize_tri_state_bool(val1)
                        if parsed_ai is not None:
                            target_cfg["ai_gen"] = parsed_ai
                        continue
                    elif is_split_sheet and (col0_clean.startswith("いいね") or "連動いいね" in col0_clean):
                        parsed_lk = normalize_tri_state_bool(val1)
                        if parsed_lk is not None:
                            target_cfg["like_enabled"] = parsed_lk
                        continue
                    elif is_split_sheet and (col0_clean.startswith("フォロー") or "連動フォロー" in col0_clean):
                        parsed_fl = normalize_tri_state_bool(val1)
                        if parsed_fl is not None:
                            target_cfg["follow_enabled"] = parsed_fl
                        continue
                    elif is_split_sheet and ("実行間隔最短" in col0_clean or "間隔最短" in col0_clean):
                        try: target_cfg["min_interval"] = float(val1)
                        except: pass
                        continue
                    elif is_split_sheet and ("実行間隔最長" in col0_clean or "間隔最長" in col0_clean):
                        try: target_cfg["max_interval"] = float(val1)
                        except: pass
                        continue
                    elif is_split_sheet and "連続処理件数最小" in col0_clean:
                        try: target_cfg["min_batch"] = int(float(val1))
                        except: pass
                        continue
                    elif is_split_sheet and "連続処理件数最大" in col0_clean:
                        try: target_cfg["max_batch"] = int(float(val1))
                        except: pass
                        continue
                    elif (not col0_clean.startswith("受信")) and (col0_clean in ("メモ", "memo") or col0_clean.startswith("メモ(") or col0_clean.startswith("メモ（")):
                        target_cfg["memo"] = val1
                        continue
                    elif (not col0_clean.startswith("受信")) and ("固定1日最大" in col0_clean or ("固定" in col0_clean and "最大投稿数" in col0_clean)):
                        target_cfg["fixed_daily_max"] = _parse_int_limit(val1, 0)
                        continue
                    elif (not col0_clean.startswith("受信")) and ("ai1日最大" in col0_clean or ("ai" in col0_clean and "最大投稿数" in col0_clean)):
                        target_cfg["ai_daily_max"] = _parse_int_limit(val1, 0)
                        continue

                    if any(m in col0_clean for m in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "dmpin", "dmpasscode", "passcode"]):
                        target_cfg["dm_passcode"] = val1[:-2] if val1.endswith(".0") and val1[:-2].isdigit() else val1
                    elif "対象取得モード" in col0_clean:
                        target_cfg["target_mode"] = val1
                        if is_split_sheet:
                            target_cfg["mode"] = val1
                    elif "ランダムインターバル最小" in col0_clean:
                        try: target_cfg["target_min_sec"] = float(val1)
                        except: pass
                    elif "ランダムインターバル最大" in col0_clean:
                        try: target_cfg["target_max_sec"] = float(val1)
                        except: pass
                    elif "取得スクロール回数上限" in col0_clean:
                        try: target_cfg["scroll_limit"] = int(float(val1))
                        except: pass
                    elif "ターゲット件数" in col0_clean:
                        try: target_cfg["target_count"] = int(float(val1))
                        except: pass
                    elif "ホップ上限" in col0_clean or "parenthop" in col0_clean:
                        try: target_cfg["reply_parent_hop_limit"] = max(0, int(float(val1)))
                        except: pass
                    elif "url巡回上限" in col0_clean or "巡回上限" in col0_clean or "urllooplimit" in col0_clean:
                        try: target_cfg["reply_url_loop_limit"] = max(0, int(float(val1)))
                        except: pass
                    elif "aiエンジン" in col0_clean:
                        target_cfg["ai_engine"] = val1
                    elif "aiモデル" in col0_clean or col0_clean in ["モデル", "モデル名", "aimodel", "model"]:
                        target_cfg["ai_model"] = val1
                    elif (
                        any(m in col0_clean for m in ["aiフォールバック", "フォールバック候補", "予備ai", "予備モデル", "切替ai", "aifallback"])
                        or (("フォールバック" in col0_clean or "fallback" in col0_clean) and "失敗" not in col0_clean and "スキップ" not in col0_clean)
                    ):
                        target_cfg["ai_fallback_models"] = val1
                    elif "ai専用ウィンドウ" in col0_clean:
                        parsed_dw = normalize_tri_state_bool(val1)
                        target_cfg["ai_dedicated_window"] = True if parsed_dw is None else parsed_dw
                    elif "aiapiキー" in col0_clean or "接続url" in col0_clean:
                        target_cfg["ai_api_key"] = val1
                    elif "aiプロンプト" in col0_clean:
                        target_cfg["ai_prompt"] = val1
                    elif any(m in col0_clean for m in ["メディア読込ブロック", "通信軽量化", "ブロック方式"]):
                        target_cfg["block_media"] = normalize_media_block_mode(val1, default="2")
                    elif any(m in col0_clean for m in ["稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours", "activehour"]) or ("投稿時間" in col0_clean and "最大投稿数" not in col0_clean):
                        target_cfg["active_hours"] = val1
                    elif "ターゲット選別モード" in col0_clean or col0_clean == "ターゲット選別":
                        flags["found_target_filter_section"] = True
                        target_cfg["target_filter"]["mode"] = normalize_target_filter_mode(val1)
                    elif "狙いたいターゲット条件" in col0_clean or "ターゲット条件" in col0_clean:
                        flags["found_target_filter_section"] = True
                        target_cfg["target_filter"]["target_condition"] = "" if val1.lower() in ("off", "none", "なし", "無効") else val1
                    elif "除外したい対象" in col0_clean or "除外条件" in col0_clean or "判定ng条件" in col0_clean:
                        flags["found_target_filter_section"] = True
                        target_cfg["target_filter"]["exclude_condition"] = "" if val1.lower() in ("off", "none", "なし", "無効") else val1
                    elif "高速ngワード" in col0_clean or "ngワード除外" in col0_clean:
                        flags["found_target_filter_section"] = True
                        target_cfg["target_filter"]["ng_words"] = "" if val1.lower() in ("off", "none", "なし", "無効") else val1
                    elif "プロフ＆直近ポスト" in col0_clean or "プロフ&直近ポスト" in col0_clean or "直近ポスト追加取得" in col0_clean:
                        flags["found_target_filter_section"] = True
                        parsed_fp = normalize_tri_state_bool(val1)
                        target_cfg["target_filter"]["fetch_profile_and_posts"] = True if parsed_fp is None else parsed_fp
                    elif "ai判定失敗時" in col0_clean or "送信せずスキップ" in col0_clean:
                        flags["found_target_filter_section"] = True
                        parsed_snf = normalize_tri_state_bool(val1)
                        target_cfg["target_filter"]["strict_no_fallback"] = True if parsed_snf is None else parsed_snf
                    elif "画面表示" in col0_clean or "showbrowser" in col0_clean:
                        flags["found_anti_detection_section"] = True
                        parsed_sb = normalize_tri_state_bool(val1)
                        if parsed_sb is not None:
                            target_cfg["anti_detection"]["show_browser"] = parsed_sb
                    elif "ヘッドレス" in col0_clean or "headless" in col0_clean:
                        flags["found_anti_detection_section"] = True
                        parsed_hl = normalize_tri_state_bool(val1, invert=True)
                        if parsed_hl is not None:
                            target_cfg["anti_detection"]["show_browser"] = parsed_hl
                    elif any(m in col0_clean for m in ["同時稼働ガード", "同時起動ガード", "重複ガード", "simultaneousguard"]):
                        flags["found_anti_detection_section"] = True
                        parsed_sg = normalize_tri_state_bool(val1)
                        if parsed_sg is not None:
                            target_cfg["anti_detection"]["simultaneous_guard"] = parsed_sg
                    elif any(m in col0_clean for m in ["ステルス", "環境整合", "stealthenv", "stealth"]):
                        flags["found_anti_detection_section"] = True
                        parsed_st = normalize_tri_state_bool(val1)
                        if parsed_st is not None:
                            target_cfg["anti_detection"]["stealth_env_guard"] = parsed_st
                    elif any(m in col0_clean for m in ["起動時ウォームアップ", "アプリ起動時ウォームアップ", "初回起動時ウォームアップ", "startupwarmup"]):
                        flags["found_anti_detection_section"] = True
                        flags["found_startup_warmup_row"] = True
                        parsed_su = normalize_tri_state_bool(val1)
                        if parsed_su is not None:
                            target_cfg["anti_detection"]["startup_warmup"] = parsed_su
                    elif any(m in col0_clean for m in ["待機中ウォームアップ", "待機ウォームアップ", "waitwarmup"]):
                        flags["found_anti_detection_section"] = True
                        flags["found_wait_warmup_row"] = True
                        parsed_wu_wait = normalize_tri_state_bool(val1)
                        if parsed_wu_wait is not None:
                            target_cfg["anti_detection"]["wait_warmup"] = parsed_wu_wait
                    elif any(m in col0_clean for m in ["ウォームアップ", "warmup", "慣らし運転"]):
                        flags["found_anti_detection_section"] = True
                        parsed_wu = normalize_warmup_mode_excel(val1)
                        if parsed_wu:
                            target_cfg["anti_detection"]["warmup_mode"] = parsed_wu
                    elif any(m in col0_clean for m in ["生成不可時", "同一ai再試行回数", "同一ai再試行", "retrysameai", "ai失敗時リトライ", "失敗時リトライ", "次エンジン"]):
                        flags["found_skip_behavior_section"] = True
                        if any(k in col0_clean for k in ("回数", "count", "リトライ", "次エンジン")):
                            flags["found_skip_retry_count_row"] = True
                            m_cnt = re.search(r'(\d+)', val1.translate(_FULLWIDTH_TRANS))
                            if m_cnt:
                                try:
                                    target_cfg["skip_behavior"]["retry_same_ai_count"] = max(1, int(m_cnt.group(1)))
                                except Exception:
                                    pass
                        else:
                            flags["found_skip_retry_enabled_row"] = True
                            parsed_sr = normalize_tri_state_bool(val1)
                            if parsed_sr is not None:
                                target_cfg["skip_behavior"]["retry_same_ai_enabled"] = parsed_sr
                    elif any(m in col0_clean for m in ["スキップ時待機時間最小", "スキップ時待機最小", "スキップ待機最小", "skipwaitmin"]):
                        flags["found_skip_behavior_section"] = True
                        flags["found_skip_wait_min_row"] = True
                        target_cfg["skip_behavior"]["skip_wait_min_minutes"] = _parse_float_minutes(val1, 0.0)
                    elif any(m in col0_clean for m in ["スキップ時待機時間最大", "スキップ時待機最大", "スキップ待機最大", "skipwaitmax"]):
                        flags["found_skip_behavior_section"] = True
                        flags["found_skip_wait_max_row"] = True
                        target_cfg["skip_behavior"]["skip_wait_max_minutes"] = _parse_float_minutes(val1, 0.0)
                    elif "スキップ時待機" in col0_clean or "スキップ待機" in col0_clean:
                        flags["found_skip_behavior_section"] = True
                        norm_range = val1.translate(_FULLWIDTH_TRANS).replace("〜", "-").replace("~", "-")
                        m_rng = re.search(r'(\d+(?:\.\d+)?)\s*[-]\s*(\d+(?:\.\d+)?)', norm_range)
                        if m_rng:
                            target_cfg["skip_behavior"]["skip_wait_min_minutes"] = _parse_float_minutes(m_rng.group(1), 0.0)
                            target_cfg["skip_behavior"]["skip_wait_max_minutes"] = _parse_float_minutes(m_rng.group(2), 0.0)
                        else:
                            v_single = _parse_float_minutes(val1, 0.0)
                            target_cfg["skip_behavior"]["skip_wait_min_minutes"] = v_single
                            target_cfg["skip_behavior"]["skip_wait_max_minutes"] = v_single
                    elif any(m in col0_clean for m in ["スキップ時db登録", "スキップ時データベース登録", "スキップdb登録", "recorddbonskip"]):
                        flags["found_skip_behavior_section"] = True
                        flags["found_skip_db_row"] = True
                        parsed_sdb = normalize_tri_state_bool(val1)
                        if parsed_sdb is not None:
                            target_cfg["skip_behavior"]["record_db_on_skip"] = parsed_sdb
                    elif any(m in col0_clean for m in ["ai出力ng語句チェック", "ai出力ngチェック", "出力ng語句チェック", "aioutputngcheck"]):
                        flags["found_skip_behavior_section"] = True
                        flags["found_skip_ng_check_row"] = True
                        parsed_ngc = normalize_tri_state_bool(val1)
                        if parsed_ngc is not None:
                            target_cfg["skip_behavior"]["ai_output_ng_check_enabled"] = parsed_ngc
                    elif any(m in col0_clean for m in ["制限・429検知時", "429検知", "レート制限即停止", "制限即停止", "即座停止", "ratelimitimmediatestop"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_rate_stop_row"] = True
                        parsed_rls = normalize_tri_state_bool(val1)
                        if parsed_rls is not None:
                            target_cfg["safety_guard"]["rate_limit_immediate_stop"] = parsed_rls
                    elif any(m in col0_clean for m in ["制限検知時の待機時間", "制限時待機時間", "クールダウン時間", "0=当日停止", "ratelimitcooldownhours"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_cooldown_row"] = True
                        target_cfg["safety_guard"]["rate_limit_cooldown_hours"] = _parse_float_hours(val1, 12.0)
                    elif any(m in col0_clean for m in ["人間らしい閲覧・寄り道行動", "寄り道行動", "人間らしい閲覧", "organicbrowsing"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_organic_row"] = True
                        parsed_org = normalize_tri_state_bool(val1)
                        if parsed_org is not None:
                            target_cfg["safety_guard"]["organic_browsing_enabled"] = parsed_org
                    elif any(m in col0_clean for m in ["送信文面重複チェック", "文面重複チェック", "文面重複", "重複チェック", "duplicatetextguard"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_dup_row"] = True
                        parsed_dup = normalize_tri_state_bool(val1)
                        if parsed_dup is not None:
                            target_cfg["safety_guard"]["duplicate_text_guard_enabled"] = parsed_dup
                    elif any(m in col0_clean for m in ["起動時シャドウバンチェック", "シャドウバンチェック", "shadowbancheck"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_shadowban_check_row"] = True
                        parsed_sbc = normalize_tri_state_bool(val1)
                        if parsed_sbc is not None:
                            target_cfg["safety_guard"]["shadowban_check_enabled"] = parsed_sbc
                    elif any(m in col0_clean for m in ["シャドウバン検知時の放置日数", "シャドウバン放置日数", "放置日数", "shadowbancooldowndays"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_shadowban_days_row"] = True
                        target_cfg["safety_guard"]["shadowban_cooldown_days"] = _parse_float_days(val1, 7.0)
                    elif any(m in col0_clean for m in ["シャドウバン復旧要請", "復旧要請ポスト", "復旧要請本文", "shadowbanappeal"]):
                        flags["found_safety_guard_section"] = True
                        flags["found_sg_shadowban_appeal_row"] = True
                        target_cfg["safety_guard"]["shadowban_appeal_text"] = val1

                is_target_filter_row = any(m in col0_clean for m in [
                    "ターゲット選別", "狙いたいターゲット", "除外したい対象", "除外条件", "高速ngワード", "ngワード除外", "プロフ＆直近ポスト", "プロフ&直近ポスト", "ai判定失敗時"
                ])
                if is_target_filter_row:
                    flags["found_target_filter_section"] = True
                    if len(r) <= 1 or r[1] is None or str(r[1]).strip() == "":
                        if "高速ngワード" in col0_clean or "ngワード除外" in col0_clean:
                            target_cfg["target_filter"]["ng_words"] = ""
                        elif "除外したい対象" in col0_clean or "除外条件" in col0_clean:
                            target_cfg["target_filter"]["exclude_condition"] = ""
                    continue

                if any(m in col0_clean for m in ["画面表示", "showbrowser", "ヘッドレス", "headless", "同時稼働ガード", "同時起動ガード", "重複ガード", "ステルス", "環境整合", "起動時ウォームアップ", "待機中ウォームアップ", "ウォームアップ", "warmup", "検知対策項目"]):
                    flags["found_anti_detection_section"] = True
                    if any(m in col0_clean for m in ["起動時ウォームアップ", "アプリ起動時ウォームアップ", "初回起動時ウォームアップ", "startupwarmup"]):
                        flags["found_startup_warmup_row"] = True
                    if any(m in col0_clean for m in ["待機中ウォームアップ", "待機ウォームアップ", "waitwarmup"]):
                        flags["found_wait_warmup_row"] = True
                    continue

                if any(m in col0_clean for m in ["高度凍結回避項目", "制限・429検知時", "429検知", "レート制限即停止", "制限即停止", "即座停止", "制限検知時の待機時間", "制限時待機時間", "クールダウン時間", "人間らしい閲覧", "寄り道行動", "送信文面重複チェック", "文面重複チェック", "重複チェック", "起動時シャドウバンチェック", "シャドウバンチェック", "shadowbancheck", "シャドウバン検知時の放置日数", "シャドウバン放置日数", "shadowbancooldowndays", "シャドウバン復旧要請", "復旧要請ポスト", "復旧要請本文"]):
                    flags["found_safety_guard_section"] = True
                    if any(m in col0_clean for m in ["制限・429検知時", "429検知", "レート制限即停止", "制限即停止", "即座停止"]):
                        flags["found_sg_rate_stop_row"] = True
                    elif any(m in col0_clean for m in ["制限検知時の待機時間", "制限時待機時間", "クールダウン時間", "0=当日停止"]):
                        flags["found_sg_cooldown_row"] = True
                    elif any(m in col0_clean for m in ["人間らしい閲覧", "寄り道行動"]):
                        flags["found_sg_organic_row"] = True
                    elif any(m in col0_clean for m in ["送信文面重複チェック", "文面重複チェック", "重複チェック"]):
                        flags["found_sg_dup_row"] = True
                    elif any(m in col0_clean for m in ["起動時シャドウバンチェック", "シャドウバンチェック", "shadowbancheck"]):
                        flags["found_sg_shadowban_check_row"] = True
                    elif any(m in col0_clean for m in ["シャドウバン検知時の放置日数", "シャドウバン放置日数", "放置日数", "shadowbancooldowndays"]):
                        flags["found_sg_shadowban_days_row"] = True
                    elif any(m in col0_clean for m in ["シャドウバン復旧要請", "復旧要請ポスト", "復旧要請本文"]):
                        flags["found_sg_shadowban_appeal_row"] = True
                    continue

                if any(m in col0_clean for m in ["スキップ・再試行項目", "生成不可時", "同一ai再試行", "ai失敗時リトライ", "失敗時リトライ", "次エンジン", "スキップ時待機", "スキップ待機", "スキップ時db登録", "スキップ時データベース", "スキップdb登録", "ai出力ng語句チェック", "ai出力ngチェック", "出力ng語句チェック", "aioutputngcheck"]):
                    flags["found_skip_behavior_section"] = True
                    if any(k in col0_clean for k in ("回数", "count", "リトライ", "次エンジン")):
                        flags["found_skip_retry_count_row"] = True
                    elif any(m in col0_clean for m in ["生成不可時", "同一ai再試行", "retrysameai"]):
                        flags["found_skip_retry_enabled_row"] = True
                    if any(m in col0_clean for m in ["最小", "skipwaitmin"]):
                        flags["found_skip_wait_min_row"] = True
                    if any(m in col0_clean for m in ["最大", "skipwaitmax"]):
                        flags["found_skip_wait_max_row"] = True
                    if any(m in col0_clean for m in ["db登録", "データベース", "recorddbonskip"]):
                        flags["found_skip_db_row"] = True
                    if any(m in col0_clean for m in ["ai出力ng語句チェック", "ai出力ngチェック", "出力ng語句チェック", "aioutputngcheck"]):
                        flags["found_skip_ng_check_row"] = True
                    continue

                def _parse_row_cell(idx, def_val):
                    if idx is not None and len(r) > idx and r[idx] is not None and str(r[idx]).strip() != "":
                        return str(r[idx]).strip()
                    return def_val

                if is_auto_delete_row and len(r) >= 3:
                    flags["found_auto_delete_section"] = True
                    del_key = None
                    if "フォロー" in col0_clean or "follow" in col0_clean:
                        del_key = "follow"
                    elif "いいね" in col0_clean or "like" in col0_clean:
                        del_key = "like"
                    elif "リプライ" in col0_clean or "reply" in col0_clean:
                        del_key = "reply"
                    elif "引用" in col0_clean or "quote" in col0_clean:
                        del_key = "quote"

                    if del_key:
                        d_cfg = target_cfg["auto_delete"][del_key]
                        if auto_del_col_map is not None:
                            idx_en = auto_del_col_map.get("enabled", 2)
                            idx_min = auto_del_col_map.get("min_delay", 3)
                            idx_max = auto_del_col_map.get("max_delay", 4)
                            idx_max_run = auto_del_col_map.get("max_per_run", 5)
                            idx_unit = auto_del_col_map.get("unit", 6)
                        else:
                            idx_en, idx_min, idx_max, idx_max_run, idx_unit = 2, 3, 4, 5, 6

                        flag_raw = _parse_row_cell(idx_en, "0")
                        parsed_del_en = normalize_tri_state_bool(flag_raw)
                        d_cfg["enabled"] = bool(parsed_del_en) if parsed_del_en is not None else (flag_raw.lower() in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"])

                        raw_unit = _parse_row_cell(idx_unit, d_cfg["unit"])
                        norm_unit = normalize_time_unit(raw_unit, d_cfg["unit"])
                        d_cfg["unit"] = norm_unit

                        raw_min = _parse_row_cell(idx_min, str(d_cfg["min_delay"]))
                        raw_max = _parse_row_cell(idx_max, str(d_cfg["max_delay"]))
                        min_sec = parse_delay_to_seconds(raw_min, default_unit=norm_unit)
                        max_sec = parse_delay_to_seconds(raw_max, default_unit=norm_unit)

                        try:
                            m_min = re.search(r'(\d+(?:\.\d+)?)', str(raw_min).translate(_FULLWIDTH_TRANS))
                            min_num = float(m_min.group(1)) if m_min else float(d_cfg["min_delay"])
                        except Exception:
                            min_num = float(d_cfg["min_delay"])
                        try:
                            m_max = re.search(r'(\d+(?:\.\d+)?)', str(raw_max).translate(_FULLWIDTH_TRANS))
                            max_num = float(m_max.group(1)) if m_max else float(d_cfg["max_delay"])
                        except Exception:
                            max_num = float(d_cfg["max_delay"])

                        if min_sec > max_sec:
                            min_sec, max_sec = max_sec, min_sec
                            min_num, max_num = max_num, min_num

                        d_cfg["min_delay"] = min_num
                        d_cfg["max_delay"] = max_num
                        d_cfg["min_seconds"] = min_sec
                        d_cfg["max_seconds"] = max_sec

                        raw_mpr = _parse_row_cell(idx_max_run, str(d_cfg["max_per_run"]))
                        try:
                            d_cfg["max_per_run"] = max(0, int(float(str(raw_mpr).translate(_FULLWIDTH_TRANS))))
                        except Exception:
                            pass
                    continue

                if not is_split_sheet:
                    is_passcode_row = any(m in col0_clean for m in ["パスコード", "passcode", "暗号化", "pin"])
                    act_key = None
                    if not is_passcode_row and not is_auto_delete_row:
                        if "dm" in col0_clean: act_key = "dm"
                        elif "いいね" in col0_clean: act_key = "like"
                        elif "フォロー" in col0_clean: act_key = "follow"
                        elif "リプライai" in col0_clean: act_key = "reply_ai"
                        elif "引用" in col0_clean and "ai" in col0_clean: act_key = "quote_ai"
                        elif "リプライ" in col0_clean: act_key = "reply"
                        elif "引用" in col0_clean: act_key = "quote"

                    if act_key and len(r) >= 2:
                        if col_map is not None:
                            idx_mode = col_map.get("mode")
                            idx_en = col_map.get("enabled", 2 if idx_mode == 1 else 1)
                            idx_min_i = col_map.get("min_interval", idx_en + 1)
                            idx_max_i = col_map.get("max_interval", idx_en + 2)
                            idx_min_b = col_map.get("min_batch", idx_en + 3)
                            idx_max_b = col_map.get("max_batch", idx_en + 4)
                            idx_ai = col_map.get("ai_gen", idx_en + 5)
                            idx_like = col_map.get("like_enabled")
                            idx_follow = col_map.get("follow_enabled")
                        else:
                            has_mode_col = False
                            if len(r) >= 8:
                                has_mode_col = True
                            elif len(r) >= 3:
                                c1_str = str(r[1] or "").strip()
                                if any(mk in c1_str for mk in ["検索", "HOME", "URLリスト", "ニュース", "トレンド", ","]):
                                    has_mode_col = True
                            if has_mode_col:
                                idx_mode, idx_en, idx_min_i, idx_max_i, idx_min_b, idx_max_b, idx_ai = 1, 2, 3, 4, 5, 6, 7
                                idx_like = 8 if len(r) >= 10 else None
                                idx_follow = 9 if len(r) >= 10 else None
                            else:
                                idx_mode, idx_en, idx_min_i, idx_max_i, idx_min_b, idx_max_b, idx_ai = None, 1, 2, 3, 4, 5, 6
                                idx_like, idx_follow = None, None

                        if idx_mode is not None:
                            m_val = _parse_row_cell(idx_mode, "")
                            if m_val:
                                target_cfg["actions"][act_key]["mode"] = m_val
                        elif target_cfg["target_mode"]:
                            target_cfg["actions"][act_key]["mode"] = target_cfg["target_mode"]

                        flag_str = _parse_row_cell(idx_en, "1" if target_cfg["actions"][act_key]["enabled"] else "0").lower()
                        target_cfg["actions"][act_key]["enabled"] = flag_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                        try: target_cfg["actions"][act_key]["min_interval"] = float(_parse_row_cell(idx_min_i, target_cfg["actions"][act_key]["min_interval"]))
                        except: pass
                        try: target_cfg["actions"][act_key]["max_interval"] = float(_parse_row_cell(idx_max_i, target_cfg["actions"][act_key]["max_interval"]))
                        except: pass
                        try: target_cfg["actions"][act_key]["min_batch"] = int(float(_parse_row_cell(idx_min_b, target_cfg["actions"][act_key]["min_batch"])))
                        except: pass
                        try: target_cfg["actions"][act_key]["max_batch"] = int(float(_parse_row_cell(idx_max_b, target_cfg["actions"][act_key]["max_batch"])))
                        except: pass
                        ai_str = _parse_row_cell(idx_ai, "1" if target_cfg["actions"][act_key]["ai_gen"] else "0").lower()
                        target_cfg["actions"][act_key]["ai_gen"] = ai_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                        like_str = _parse_row_cell(idx_like, "1" if target_cfg["actions"][act_key].get("like_enabled") else "0").lower()
                        target_cfg["actions"][act_key]["like_enabled"] = like_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                        follow_str = _parse_row_cell(idx_follow, "1" if target_cfg["actions"][act_key].get("follow_enabled") else "0").lower()
                        target_cfg["actions"][act_key]["follow_enabled"] = follow_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
            return flags

        # 2. アカウント専用Excel (例: wqwq1320.xlsx) の新4シート「DM / リプライ / 引用リツイート」＋「共通設定・NG語句」
        #    （または7シート「DM_設定/リプライ_設定/引用RT_設定」、旧「動作設定DM/リプライ/引用リツイート」／旧「動作設定」）シートから優先読込
        split_sheet_map = [
            ("dm", ["DM", "DM_設定", "DM設定", "動作設定DM", "動作設定_DM", "動作設定dm"], {"dm"}),
            ("reply", ["リプライ", "リプ", "リプライ_設定", "リプライ設定", "リプ_設定", "動作設定リプライ", "動作設定_リプライ", "動作設定リプ"], {"リプライ", "リプ"}),
            ("quote", ["引用リツイート", "引用RT", "引用RT_設定", "引用RT設定", "引用リツイート_設定", "引用リツイート設定", "動作設定引用リツイート", "動作設定_引用リツイート", "動作設定引用RT", "動作設定_引用RT"], {"引用rt", "引用リツイート"}),
        ]
        legacy_sheet_names = ["動作設定", "設定", "アクション設定", "基本設定"]

        parsed_split_domains = {}
        flags_agg = {
            "found_auto_delete_section": True,
            "found_target_filter_section": True,
            "found_anti_detection_section": True,
            "found_startup_warmup_row": True,
            "found_wait_warmup_row": True,
            "found_skip_behavior_section": True,
            "found_skip_retry_enabled_row": True,
            "found_skip_retry_count_row": True,
            "found_skip_wait_min_row": True,
            "found_skip_wait_max_row": True,
            "found_skip_db_row": True,
            "found_skip_ng_check_row": True,
            "found_safety_guard_section": True,
            "found_sg_rate_stop_row": True,
            "found_sg_cooldown_row": True,
            "found_sg_organic_row": True,
            "found_sg_dup_row": True,
            "found_sg_shadowban_check_row": True,
            "found_sg_shadowban_days_row": True,
        }

        if target_path and os.path.exists(target_path):
            try:
                wb = self._safe_load_workbook(target_path, read_only=True)
                common_sheet = self._find_common_settings_sheet_from_wb(wb)
                ai_detail_sheet = self._find_ai_detail_sheet_from_wb(wb)
                incoming_sheet = self._find_incoming_reply_sheet_from_wb(wb)
                res["common_sheet_found"] = bool(common_sheet is not None)
                common_flags = {}
                if common_sheet is not None:
                    common_flags = _parse_operation_sheet(common_sheet, res, is_split_sheet=False)
                    _finalize_anti_det_and_sub_cfgs(res)

                ai_detail_rows = list(ai_detail_sheet.iter_rows(values_only=True)) if ai_detail_sheet is not None else []
                incoming_rows = list(incoming_sheet.iter_rows(values_only=True)) if incoming_sheet is not None else []

                matched_splits = []
                for dom_key, cand_names, bare_set in split_sheet_map:
                    hit_s = None
                    for sn in cand_names:
                        if sn in wb.sheetnames:
                            cand_ws = wb[sn]
                            sn_clean = str(sn).replace(" ", "").replace("　", "").replace("_", "").lower()
                            if sn_clean in bare_set and not _is_combined_action_sheet(cand_ws):
                                continue
                            hit_s = cand_ws
                            break
                    if hit_s is not None:
                        matched_splits.append((dom_key, hit_s))

                common_handled_keys = {
                    "found_anti_detection_section",
                    "found_startup_warmup_row",
                    "found_wait_warmup_row",
                    "found_safety_guard_section",
                    "found_sg_rate_stop_row",
                    "found_sg_cooldown_row",
                    "found_sg_organic_row",
                    "found_sg_dup_row",
                    "found_sg_shadowban_check_row",
                    "found_sg_shadowban_days_row",
                }

                if matched_splits:
                    # 案2 (7シート)・4/5シート・旧7シート・19シートモード
                    for k in flags_agg:
                        flags_agg[k] = True
                    if common_sheet is not None:
                        for ck in common_handled_keys:
                            flags_agg[ck] = bool(common_flags.get(ck, True))
                    # 未有効の旧アクション(reply_ai/quote_ai/like/follow等)が勝手にONにならないようリセット
                    res["actions"]["reply_ai"]["enabled"] = False
                    res["actions"]["quote_ai"]["enabled"] = False
                    res["actions"]["like"]["enabled"] = False
                    res["actions"]["follow"]["enabled"] = False

                    for dom_key, op_sheet in matched_splits:
                        dom_cfg = _make_domain_cfg(dom_key)
                        dom_flags = _parse_operation_sheet(op_sheet, dom_cfg, is_split_sheet=True, domain_key=dom_key)
                        if ai_detail_rows:
                            d_rows = self._extract_domain_rows_from_multi_sheet(ai_detail_rows, dom_key)
                            if d_rows:
                                detail_flags = _parse_operation_sheet(None, dom_cfg, is_split_sheet=True, domain_key=dom_key, rows_override=d_rows)
                                for fk, fv in detail_flags.items():
                                    dom_flags[fk] = bool(dom_flags.get(fk) or fv)
                        if incoming_rows and dom_key in ("dm", "reply"):
                            inc_rows = self._extract_incoming_rows_from_multi_sheet(incoming_rows, dom_key)
                            if inc_rows:
                                _parse_operation_sheet(None, dom_cfg, is_split_sheet=True, domain_key=dom_key, rows_override=inc_rows)
                        if common_sheet is not None:
                            # 共通設定・NG語句シートが存在する場合は、共通項目(安全ガード・ブラウザ対策)の値を最優先同期
                            if common_flags.get("found_safety_guard_section"):
                                dom_cfg["safety_guard"] = copy.deepcopy(res["safety_guard"])
                            if common_flags.get("found_anti_detection_section"):
                                dom_cfg["anti_detection"] = copy.deepcopy(res["anti_detection"])
                        _finalize_anti_det_and_sub_cfgs(dom_cfg)
                        parsed_split_domains[dom_key] = dom_cfg
                        for fk, fv in dom_flags.items():
                            if common_sheet is not None and fk in common_handled_keys:
                                continue
                            if not fv:
                                flags_agg[fk] = False

                        # res["actions"] へミラーリング（UI/スケジューラとの互換維持）
                        res["actions"][dom_key] = {
                            "enabled": bool(dom_cfg["enabled"]),
                            "mode": str(dom_cfg["mode"]),
                            "min_interval": float(dom_cfg["min_interval"]),
                            "max_interval": float(dom_cfg["max_interval"]),
                            "min_batch": int(dom_cfg["min_batch"]),
                            "max_batch": int(dom_cfg["max_batch"]),
                            "ai_gen": bool(dom_cfg["ai_gen"]),
                            "like_enabled": bool(dom_cfg["like_enabled"]),
                            "follow_enabled": bool(dom_cfg["follow_enabled"]),
                        }
                        if dom_key == "reply":
                            res["actions"]["reply_ai"] = {
                                **res["actions"]["reply"],
                                "enabled": False,
                                "ai_gen": True,
                            }
                        elif dom_key == "quote":
                            res["actions"]["quote_ai"] = {
                                **res["actions"]["quote"],
                                "enabled": False,
                                "ai_gen": True,
                            }

                    # 足りないドメインもデフォルト枠で埋めておく
                    for dom_key in ("dm", "reply", "quote"):
                        if dom_key not in parsed_split_domains:
                            fallback_dom = _make_domain_cfg(dom_key)
                            fallback_dom["enabled"] = False
                            _finalize_anti_det_and_sub_cfgs(fallback_dom)
                            parsed_split_domains[dom_key] = fallback_dom
                            res["actions"][dom_key]["enabled"] = False

                    # トップレベル共通キーは「最初に有効なドメイン」を優先（全てOFFなら dm → reply → quote）
                    primary_dom = next(
                        (parsed_split_domains[dk] for dk in ("dm", "reply", "quote") if parsed_split_domains[dk].get("enabled")),
                        parsed_split_domains.get("dm") or parsed_split_domains.get("reply") or parsed_split_domains.get("quote"),
                    )
                    if primary_dom:
                        for top_k in (
                            "target_mode", "target_min_sec", "target_max_sec", "scroll_limit",
                            "target_count", "reply_url_loop_limit", "reply_parent_hop_limit",
                            "ai_engine", "ai_model", "ai_fallback_models", "ai_dedicated_window",
                            "ai_api_key", "ai_prompt", "block_media", "active_hours",
                        ):
                            res[top_k] = primary_dom.get(top_k, res[top_k])
                        # dm_passcode は DM シート優先
                        dm_pc = str(parsed_split_domains.get("dm", {}).get("dm_passcode") or "").strip()
                        any_pc = next((str(parsed_split_domains[dk].get("dm_passcode") or "").strip() for dk in ("dm", "reply", "quote") if str(parsed_split_domains[dk].get("dm_passcode") or "").strip()), "")
                        if dm_pc or any_pc:
                            res["dm_passcode"] = dm_pc or any_pc

                        res["target_filter"] = copy.deepcopy(primary_dom["target_filter"])
                        res["anti_detection"] = copy.deepcopy(res["anti_detection"]) if (common_sheet is not None and common_flags.get("found_anti_detection_section")) else copy.deepcopy(primary_dom["anti_detection"])
                        res["skip_behavior"] = copy.deepcopy(primary_dom["skip_behavior"])
                        res["safety_guard"] = copy.deepcopy(res["safety_guard"]) if (common_sheet is not None and common_flags.get("found_safety_guard_section")) else copy.deepcopy(primary_dom["safety_guard"])

                        # 自動削除は各ドメインの該当アクション設定を統合（DM等の共通項目 follow/like も対応シート優先、無ければ primary）
                        merged_del = copy.deepcopy(primary_dom["auto_delete"])
                        for dk, act_del_key in (("reply", "reply"), ("quote", "quote")):
                            if dk in parsed_split_domains:
                                dk_del = parsed_split_domains[dk]["auto_delete"].get(act_del_key)
                                if isinstance(dk_del, dict):
                                    merged_del[act_del_key] = copy.deepcopy(dk_del)
                        # follow / like 自動解除はいずれかの有効ドメインでONなら有効値採用
                        for common_del_k in ("follow", "like"):
                            for dk in ("dm", "reply", "quote"):
                                d_sub = parsed_split_domains.get(dk, {}).get("auto_delete", {}).get(common_del_k)
                                if isinstance(d_sub, dict) and d_sub.get("enabled"):
                                    merged_del[common_del_k] = copy.deepcopy(d_sub)
                                    break
                        res["auto_delete"] = merged_del
                else:
                    # 旧1シート「動作設定」互換読込
                    op_sheet = next((wb[sname] for sname in legacy_sheet_names if sname in wb.sheetnames), None)
                    if op_sheet is not None:
                        flags_agg = _parse_operation_sheet(op_sheet, res, is_split_sheet=False)
                    _finalize_anti_det_and_sub_cfgs(res)
                    for dom_key in ("dm", "reply", "quote"):
                        dom_cfg = _make_domain_cfg(dom_key)
                        # reply_ai / quote_ai がONなら reply / quote のドメインへ集約
                        if dom_key == "reply" and not dom_cfg["enabled"] and res["actions"].get("reply_ai", {}).get("enabled"):
                            dom_cfg.update({
                                "enabled": True,
                                "mode": res["actions"]["reply_ai"]["mode"],
                                "min_interval": res["actions"]["reply_ai"]["min_interval"],
                                "max_interval": res["actions"]["reply_ai"]["max_interval"],
                                "min_batch": res["actions"]["reply_ai"]["min_batch"],
                                "max_batch": res["actions"]["reply_ai"]["max_batch"],
                                "ai_gen": True,
                                "like_enabled": res["actions"]["reply_ai"].get("like_enabled", False),
                                "follow_enabled": res["actions"]["reply_ai"].get("follow_enabled", False),
                            })
                        elif dom_key == "quote" and not dom_cfg["enabled"] and res["actions"].get("quote_ai", {}).get("enabled"):
                            dom_cfg.update({
                                "enabled": True,
                                "mode": res["actions"]["quote_ai"]["mode"],
                                "min_interval": res["actions"]["quote_ai"]["min_interval"],
                                "max_interval": res["actions"]["quote_ai"]["max_interval"],
                                "min_batch": res["actions"]["quote_ai"]["min_batch"],
                                "max_batch": res["actions"]["quote_ai"]["max_batch"],
                                "ai_gen": True,
                                "like_enabled": res["actions"]["quote_ai"].get("like_enabled", False),
                                "follow_enabled": res["actions"]["quote_ai"].get("follow_enabled", False),
                            })
                        parsed_split_domains[dom_key] = dom_cfg

                wb.close()
            except Exception:
                pass

            if not parsed_split_domains:
                _finalize_anti_det_and_sub_cfgs(res)
                for dom_key in ("dm", "reply", "quote"):
                    parsed_split_domains[dom_key] = _make_domain_cfg(dom_key)
            res["per_action"] = parsed_split_domains

            if not flags_agg.get("found_auto_delete_section", True):
                try:
                    self.ensure_auto_delete_section(target_path)
                except Exception:
                    pass
            if not flags_agg.get("found_target_filter_section", True):
                try:
                    self.ensure_target_filter_section(target_path)
                except Exception:
                    pass
            if (not flags_agg.get("found_anti_detection_section", True)) or (not flags_agg.get("found_startup_warmup_row", True)) or (not flags_agg.get("found_wait_warmup_row", True)):
                try:
                    self.ensure_anti_detection_section(target_path)
                except Exception:
                    pass
            if (
                (not flags_agg.get("found_skip_behavior_section", True))
                or (not flags_agg.get("found_skip_retry_enabled_row", True))
                or (not flags_agg.get("found_skip_retry_count_row", True))
                or (not flags_agg.get("found_skip_wait_min_row", True))
                or (not flags_agg.get("found_skip_wait_max_row", True))
                or (not flags_agg.get("found_skip_db_row", True))
                or (not flags_agg.get("found_skip_ng_check_row", True))
            ):
                try:
                    self.ensure_skip_behavior_section(target_path)
                except Exception:
                    pass
            if (
                (not flags_agg.get("found_safety_guard_section", True))
                or (not flags_agg.get("found_sg_rate_stop_row", True))
                or (not flags_agg.get("found_sg_cooldown_row", True))
                or (not flags_agg.get("found_sg_organic_row", True))
                or (not flags_agg.get("found_sg_dup_row", True))
                or (not flags_agg.get("found_sg_shadowban_check_row", True))
                or (not flags_agg.get("found_sg_shadowban_days_row", True))
            ):
                try:
                    self.ensure_safety_guard_section(target_path)
                except Exception:
                    pass

            try:
                res["ai_output_ng_words"] = self.load_ai_output_ng_words(target_path_override=target_path)
            except Exception:
                res["ai_output_ng_words"] = [d["phrase"] for d in _default_ai_output_ng_words() if d["enabled"]]

            try:
                self.ensure_ai_engine_notes(target_path)
            except Exception:
                pass
        else:
            _finalize_anti_det_and_sub_cfgs(res)
            for dom_key in ("dm", "reply", "quote"):
                res["per_action"][dom_key] = _make_domain_cfg(dom_key)

        return res

    def _find_common_settings_sheet_from_wb(self, wb):
        """「共通設定」または旧「共通設定・NG語句」シートを探索して返す（未存在時は None）"""
        if wb is None:
            return None
        for cand in ("共通設定", "共通設定・NG語句", "共通設定NG語句", "共通設定_NG語句"):
            if cand in wb.sheetnames:
                return wb[cand]
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").replace("・", "").lower()
            if sn in ("共通設定", "共通設定ng語句"):
                return wb[sname]
        return None

    def _find_ng_words_sheet_from_wb(self, wb):
        """「NG語句」または「AI出力NG語句」シートを探索して返す（未存在時は None）"""
        if wb is None:
            return None
        ng_aliases = {"ng語句", "ai出力ng語句", "ai出力ngワード", "出力ng語句", "出力ngワード", "aing語句"}
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").lower()
            if sn in ng_aliases:
                return wb[sname]
        return None

    def _find_ai_detail_sheet_from_wb(self, wb):
        """案2「AIプロンプト・詳細設定」シートを探索して返す（未存在時は None）"""
        if wb is None:
            return None
        for cand in ("AIプロンプト・詳細設定", "AIプロンプト詳細設定", "AIプロンプト・詳細", "AIプロンプト詳細"):
            if cand in wb.sheetnames:
                return wb[cand]
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").replace("・", "").lower()
            if sn in ("aiプロンプト詳細設定", "aiプロンプト詳細"):
                return wb[sname]
        return None

    def _find_incoming_reply_sheet_from_wb(self, wb):
        """案2「受信DM・受信リプ返信」シートを探索して返す（未存在時は None）"""
        if wb is None:
            return None
        for cand in ("受信DM・受信リプ返信", "受信DM受信リプ返信", "受信DM・リプ返信", "受信自動返信"):
            if cand in wb.sheetnames:
                return wb[cand]
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").replace("・", "").lower()
            if sn in ("受信dm受信リプ返信", "受信dmリプ返信", "受信自動返信"):
                return wb[sname]
        return None

    @staticmethod
    def _extract_domain_rows_from_multi_sheet(rows: list, dom_key: str) -> list:
        """「AIプロンプト・詳細設定」シートから指定ドメイン（dm / reply / quote）の行ブロックを切り出す"""
        if not rows:
            return []
        dk = str(dom_key or "").strip().lower()
        cur_dom = None
        out = []
        for r in rows:
            if not r:
                continue
            a_str = str(r[0] or "").strip()
            a_clean = a_str.replace(" ", "").replace("　", "").lower()
            if a_str.startswith("▼"):
                if "引用" in a_clean or "quote" in a_clean:
                    cur_dom = "quote"
                elif "リプライ" in a_clean or "リプ用" in a_clean or "reply" in a_clean:
                    cur_dom = "reply"
                elif "dm" in a_clean:
                    cur_dom = "dm"
                else:
                    cur_dom = None
                if cur_dom == dk:
                    out.append(r)
                continue
            if cur_dom == dk:
                out.append(r)
        return out

    @staticmethod
    def _extract_incoming_rows_from_multi_sheet(rows: list, dom_key: str) -> list:
        """「受信DM・受信リプ返信」シートから指定ドメイン（dm / reply）の行ブロックを切り出す"""
        if not rows:
            return []
        dk = str(dom_key or "").strip().lower()
        if dk not in ("dm", "reply"):
            return []
        cur_dom = None
        out = []
        for r in rows:
            if not r:
                continue
            a_str = str(r[0] or "").strip()
            a_clean = a_str.replace(" ", "").replace("　", "").lower()
            if a_str.startswith("【"):
                if "受信dm" in a_clean:
                    cur_dom = "dm"
                elif "受信リプ" in a_clean:
                    cur_dom = "reply"
                else:
                    cur_dom = None
            if cur_dom == dk:
                out.append(r)
        return out

    @staticmethod
    def _extract_vertical_section_rows(raw_rows: list, section_keywords: tuple[str, ...]) -> list:
        """縦並び統合シートから指定セクション（【検索キーワード...】等）の次の【バナー】直前までの行を切り出す"""
        if not raw_rows:
            return []
        in_sec = False
        out = []
        for r in raw_rows:
            a_str = str(r[0] or "").strip() if r else ""
            a_clean = a_str.replace(" ", "").replace("　", "").replace("_", "").lower()
            if a_str.startswith("【"):
                if in_sec:
                    break
                if any(kw in a_clean for kw in section_keywords):
                    in_sec = True
                    continue
            elif in_sec:
                out.append(r)
        return out

    @staticmethod
    def _has_vertical_list_sections(raw_rows: list) -> bool:
        return _has_vertical_list_sections(raw_rows)

    @staticmethod
    def _is_combined_action_sheet(ws) -> bool:
        return _is_combined_action_sheet(ws)

    def _is_plan1_or_plan2_list_sheet(self, ws) -> bool:
        if ws is None:
            return False
        t_clean = str(getattr(ws, "title", "") or "").replace(" ", "").replace("　", "").replace("_", "").lower()
        if t_clean in ("dmリスト", "リプライリスト", "リプリスト", "引用rtリスト", "引用リツイートリスト"):
            return True
        return _is_combined_action_sheet(ws)

    def _is_plan2_workbook(self, wb) -> bool:
        """統合4シート（Plan 1）または案2 7シート構成ワークブックかどうかを判定"""
        if wb is None:
            return False
        if (
            self._find_common_settings_sheet_from_wb(wb) is not None
            or self._find_ng_words_sheet_from_wb(wb) is not None
            or self._find_ai_detail_sheet_from_wb(wb) is not None
            or self._find_incoming_reply_sheet_from_wb(wb) is not None
        ):
            return True
        plan2_clean_names = {
            "dm設定", "リプライ設定", "リプ設定", "引用rt設定", "引用リツイート設定",
            "dmリスト", "リプライリスト", "リプリスト", "引用rtリスト", "引用リツイートリスト",
        }
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").replace("・", "").lower()
            if sn in plan2_clean_names or _is_combined_action_sheet(wb[sname]):
                return True
        return False

    def _get_operation_sheets_from_wb(self, wb, action_type: str = "") -> list:
        """
        統合4シート（DM / リプライ / 引用リツイート）、7シート（DM_設定 / リプライ_設定 / 引用RT_設定）、
        旧3シート（動作設定DM / 動作設定リプライ / 動作設定引用リツイート）、または旧「動作設定」シートのリストを返す。
        action_type が空の場合は該当する全シート、指定ありの場合は該当ドメインシートを返す。
        """
        split_map = {
            "dm": (["DM", "DM_設定", "DM設定", "動作設定DM", "動作設定_DM", "動作設定dm"], {"dm"}),
            "reply": (["リプライ", "リプ", "リプライ_設定", "リプライ設定", "リプ_設定", "動作設定リプライ", "動作設定_リプライ", "動作設定リプ"], {"リプライ", "リプ"}),
            "quote": (["引用リツイート", "引用RT", "引用RT_設定", "引用RT設定", "引用リツイート_設定", "引用リツイート設定", "動作設定引用リツイート", "動作設定_引用リツイート", "動作設定引用RT", "動作設定_引用RT"], {"引用rt", "引用リツイート"}),
        }
        act_low = str(action_type or "").strip().lower()
        split_found = []
        for dom_k in ("dm", "reply", "quote"):
            cand_names, bare_set = split_map[dom_k]
            hit = None
            for sn in cand_names:
                if sn in wb.sheetnames:
                    cand_ws = wb[sn]
                    sn_clean = str(sn).replace(" ", "").replace("　", "").replace("_", "").lower()
                    if sn_clean in bare_set and not _is_combined_action_sheet(cand_ws):
                        continue
                    hit = cand_ws
                    break
            if hit is not None:
                split_found.append((dom_k, hit))
        if split_found:
            if act_low:
                want_k = "dm" if "dm" in act_low else ("quote" if ("quote" in act_low or "引用" in act_low) else ("reply" if ("reply" in act_low or "リプ" in act_low) else ""))
                if want_k:
                    matched = [sh for dk, sh in split_found if dk == want_k]
                    if matched:
                        return matched
            return [sh for _, sh in split_found]
        for sname in ["動作設定", "設定", "アクション設定", "基本設定"]:
            if sname in wb.sheetnames:
                return [wb[sname]]
        return []

    def ensure_auto_delete_section(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群に
        【実行後の自動削除・解除設定】セクションが無い場合のみ、初期値(すべてOFF=0)で自動追記する。
        Excel編集中(PermissionError)の場合は安全にスキップする。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

            wb = openpyxl.load_workbook(target_path)
            if self._find_ai_detail_sheet_from_wb(wb) is not None:
                wb.close()
                return False
            target_sheets = self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            thin = Side(style="thin", color="94A3B8")
            border_std = Border(top=thin, left=thin, bottom=thin, right=thin)
            rose_side = Side(style="thin", color="9F1239")
            border_sec = Border(top=rose_side, left=rose_side, bottom=rose_side, right=rose_side)
            note_side = Side(style="thin", color="FDA4AF")
            border_note = Border(top=note_side, left=note_side, bottom=note_side, right=note_side)

            headers = [
                ("自動削除アクション", "334155", "FFF1F2", "left", True),
                ("対象説明", "475569", "F8FAFC", "left", False),
                ("自動削除(1=ON/0=OFF)", "BE123C", "FFE4E6", "right", True),
                ("削除までの最小時間", "0F766E", "CCFBF1", "right", True),
                ("削除までの最大時間", "0F766E", "CCFBF1", "right", True),
                ("1回の最大削除件数(0=全件)", "0369A1", "E0F2FE", "right", True),
                ("時間単位(分/秒/時間)", "B45309", "FEF3C7", "right", True),
                ("備考", "475569", "F8FAFC", "left", False),
                ("", "475569", "F8FAFC", "left", False),
                ("", "475569", "F8FAFC", "left", False),
                ("安全仕様・補足", "475569", "F8FAFC", "left", False),
            ]
            matrix = [
                ["自動削除 フォロー解除", "ツールでフォローした相手を指定ランダム時間後に自動フォロー解除", 0, 60, 180, 10, "分", "ツール実行分のみ対象", "", "", "既存フォローは解除せずツール履歴(follow)のみ解除（1=ON / 0=OFF）"],
                ["自動削除 いいね解除", "ツールでいいねした投稿を指定ランダム時間後に自動いいね解除", 0, 60, 180, 10, "分", "ツール実行分のみ対象", "", "", "連動いいね・単体いいね両方を対象に指定時間後に取り消し"],
                ["自動削除 リプライ削除", "ツールが送信した自分のリプライを指定ランダム時間後に自動削除", 0, 120, 360, 10, "分", "自分の送信リプライのみ", "", "", "AI生成リプライ・定型リプライ両方の自ポストのみを削除（重複防止DBは維持）"],
                ["自動削除 引用リツイート削除", "ツールが投稿した自分の引用RTを指定ランダム時間後に自動削除", 0, 120, 360, 10, "分", "自分の投稿引用RTのみ", "", "", "AI生成引用RT・定型引用RT両方の自ポストのみを削除（重複防止DBは維持）"],
            ]

            any_updated = False
            for op_sheet in target_sheets:
                has_sec = False
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    if "自動削除" in c0 or "自動解除" in c0 or "フォロー解除" in c0:
                        has_sec = True
                        break
                if has_sec:
                    continue

                last_row = 0
                for r_idx in range(1, op_sheet.max_row + 1):
                    if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                        last_row = r_idx

                spacer_row = last_row + 1
                sec_row = spacer_row + 1
                hdr_row = sec_row + 1
                data_start = hdr_row + 1

                op_sheet.row_dimensions[spacer_row].height = 12
                op_sheet.row_dimensions[sec_row].height = 26
                op_sheet.cell(row=sec_row, column=1, value="【実行後の自動削除・解除設定（指定ランダム時間経過後に自動実行）】")
                for c_idx in range(1, 12):
                    cell = op_sheet.cell(row=sec_row, column=c_idx)
                    cell.fill = PatternFill(start_color="9F1239", end_color="9F1239", fill_type="solid")
                    cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.border = border_sec

                op_sheet.row_dimensions[hdr_row].height = 28
                for c_idx, (h_lbl, h_fill, _, h_align, _) in enumerate(headers, start=1):
                    cell = op_sheet.cell(row=hdr_row, column=c_idx, value=h_lbl)
                    cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
                    cell.border = border_std

                for r_off, row_vals in enumerate(matrix):
                    r_num = data_start + r_off
                    op_sheet.row_dimensions[r_num].height = 28
                    for c_idx, val in enumerate(row_vals, start=1):
                        _, _, c_fill, c_align, c_bold = headers[c_idx - 1]
                        cell = op_sheet.cell(row=r_num, column=c_idx, value=val)
                        cell.fill = PatternFill(start_color=c_fill, end_color=c_fill, fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=c_bold, color="0F172A")
                        cell.alignment = Alignment(horizontal=c_align, vertical="center", wrap_text=(c_idx in (2, 11)))
                        cell.border = border_std

                note_spacer = data_start + len(matrix)
                note_row = note_spacer + 1
                op_sheet.row_dimensions[note_spacer].height = 10
                op_sheet.row_dimensions[note_row].height = 26
                op_sheet.cell(row=note_row, column=1, value="※時間単位の指定方法")
                op_sheet.cell(row=note_row, column=2, value="G列に「分」「秒」「時間」を指定可（例: 30秒〜60秒、60分〜180分、2時間〜6時間 / 最小〜最大の間でランダム決定）")
                for c_idx in range(1, 12):
                    cell = op_sheet.cell(row=note_row, column=c_idx)
                    cell.fill = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
                    cell.font = Font(name="Meiryo UI", size=10, bold=(c_idx == 1), color="881337")
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.border = border_note
                any_updated = True

            if any_updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return any_updated
        except PermissionError:
            return False
        except Exception:
            return False

    def ensure_target_filter_section(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群に
        【ターゲット自動選別・AIフィルタ設定】セクションが無い場合のみ、初期値(選別モード=0=OFF)で安全追記する。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

            wb = openpyxl.load_workbook(target_path)
            if self._find_ai_detail_sheet_from_wb(wb) is not None:
                wb.close()
                return False
            target_sheets = self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            thin = Side(style="thin", color="94A3B8")
            border_std = Border(top=thin, left=thin, bottom=thin, right=thin)
            teal_side = Side(style="thin", color="0F766E")
            border_sec = Border(top=teal_side, left=teal_side, bottom=teal_side, right=teal_side)
            d_tf = _default_target_filter_settings()
            rows_def = [
                ("ターゲット選別モード", "0=OFF", "0=OFF(通常) / 1=判定して実行(合格者のみ送信＆スキップ分を自動補充) / 2=合格者抽出のみ(ターゲット履歴シートへ保存)", "right", "CCFBF1"),
                ("狙いたいターゲット条件", d_tf["target_condition"], "AIが「合格(PASS)」と判定する対象像（例: 大阪の在籍・出稼ぎ先を探している女性本人）", "left", "F0FDFA"),
                ("除外したい対象（AI判定NG条件）", d_tf["exclude_condition"], "AIが「対象外(SKIP)」として除外する条件（店舗・スカウト・男性客・判断不能など）", "left", "FFF1F2"),
                ("高速NGワード除外(,区切り)", d_tf["ng_words"], "投稿文・表示名・自己紹介に含まれるとAI送信前に0秒で即除外する単語（選別ON時のみ有効）", "left", "FEF3C7"),
                ("プロフ＆直近ポスト追加取得(1=ON/0=OFF)", 1, "1=NGワード通過後にプロフィール自己紹介＋直近ポスト最大3件も取得してAI判定精度を上げる", "right", "F0FDFA"),
                ("AI判定失敗時は送信せずスキップ(1=安全スキップ/0=定型文フォールバック)", 1, "1=選別ON時にAIエラー・判定不能が起きても定型テンプレートを誤送信せず安全にスキップする（推奨）", "right", "FEF2F2"),
            ]

            any_updated = False
            for op_sheet in target_sheets:
                has_sec = False
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    if "ターゲット選別" in c0 or "狙いたいターゲット" in c0 or "高速NGワード" in c0:
                        has_sec = True
                        break
                if has_sec:
                    continue

                last_row = 0
                for r_idx in range(1, op_sheet.max_row + 1):
                    if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                        last_row = r_idx

                spacer_row = last_row + 1
                sec_row = spacer_row + 1
                hdr_row = sec_row + 1
                data_start = hdr_row + 1

                op_sheet.row_dimensions[spacer_row].height = 12
                op_sheet.row_dimensions[sec_row].height = 26
                op_sheet.cell(row=sec_row, column=1, value="【ターゲット自動選別・AIフィルタ設定（検索ノイズ除去＆誤爆防止）】")
                for c_idx in range(1, 12):
                    cell = op_sheet.cell(row=sec_row, column=c_idx)
                    cell.fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
                    cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    cell.border = border_sec

                hdr_defs = [
                    (1, "ターゲット選別項目", "134E4A", "left"),
                    (2, "設定値", "0F766E", "left"),
                    (3, "説明・動作仕様", "475569", "left"),
                ]
                op_sheet.row_dimensions[hdr_row].height = 26
                for col_i, h_lbl, h_fill, h_align in hdr_defs:
                    cell = op_sheet.cell(row=hdr_row, column=col_i, value=h_lbl)
                    cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                    cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                    cell.alignment = Alignment(horizontal=h_align, vertical="center")
                    cell.border = border_std

                for r_off, (k_lbl, v_val, d_val, v_align, v_fill) in enumerate(rows_def):
                    r_num = data_start + r_off
                    op_sheet.row_dimensions[r_num].height = 42 if len(str(v_val)) > 30 else 28
                    c1 = op_sheet.cell(row=r_num, column=1, value=k_lbl)
                    c1.fill = PatternFill(start_color="CCFBF1", end_color="CCFBF1", fill_type="solid")
                    c1.font = Font(name="Meiryo UI", size=10, bold=True, color="134E4A")
                    c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    c1.border = border_std

                    c2 = op_sheet.cell(row=r_num, column=2, value=v_val)
                    c2.fill = PatternFill(start_color=v_fill, end_color=v_fill, fill_type="solid")
                    c2.font = Font(name="Meiryo UI", size=10, bold=(v_align == "right"), color="0F172A")
                    c2.alignment = Alignment(horizontal=v_align, vertical="center", wrap_text=True)
                    c2.border = border_std

                    c3 = op_sheet.cell(row=r_num, column=3, value=d_val)
                    c3.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                    c3.font = Font(name="Meiryo UI", size=10, bold=False, color="475569")
                    c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                    c3.border = border_std
                any_updated = True

            if any_updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return any_updated
        except PermissionError:
            return False
        except Exception:
            return False

    def save_target_filter_settings(self, target_path: str, patch: dict, action_type: str = "") -> bool:
        """<アカウント名>.xlsx の動作設定シート内のターゲット自動選別設定を安全に保存する"""
        if not target_path or not os.path.exists(target_path) or not isinstance(patch, dict):
            return False
        self.ensure_target_filter_section(target_path, action_type=action_type)
        wb = openpyxl.load_workbook(target_path)
        try:
            target_sheets = self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                return False

            mode_label_map = {
                "off": "0=OFF",
                "filter_and_run": "1=判定して実行",
                "extract_only": "2=合格者抽出のみ",
            }
            for op_sheet in target_sheets:
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if "ターゲット選別モード" in c0_clean or c0_clean == "ターゲット選別":
                        if "mode" in patch:
                            norm_m = normalize_target_filter_mode(patch["mode"])
                            op_sheet.cell(row=r_idx, column=2, value=mode_label_map.get(norm_m, "0=OFF"))
                    elif "狙いたいターゲット条件" in c0_clean or "ターゲット条件" in c0_clean:
                        if "target_condition" in patch:
                            op_sheet.cell(row=r_idx, column=2, value=str(patch.get("target_condition") or "").strip())
                    elif "除外したい対象" in c0_clean or "除外条件" in c0_clean or "判定ng条件" in c0_clean:
                        if "exclude_condition" in patch:
                            op_sheet.cell(row=r_idx, column=2, value=str(patch.get("exclude_condition") or "").strip())
                    elif "高速ngワード" in c0_clean or "ngワード除外" in c0_clean:
                        if "ng_words" in patch:
                            op_sheet.cell(row=r_idx, column=2, value=str(patch.get("ng_words") or "").strip())
                    elif "プロフ＆直近ポスト" in c0_clean or "プロフ&直近ポスト" in c0_clean or "直近ポスト追加取得" in c0_clean:
                        if "fetch_profile_and_posts" in patch:
                            op_sheet.cell(row=r_idx, column=2, value=(1 if patch.get("fetch_profile_and_posts") else 0))
                    elif "ai判定失敗時" in c0_clean or "送信せずスキップ" in c0_clean:
                        if "strict_no_fallback" in patch:
                            op_sheet.cell(row=r_idx, column=2, value=(1 if patch.get("strict_no_fallback") else 0))

            normalize_workbook_styles(wb, repair_buffer_rows=True)
            wb.save(target_path)
            return True
        finally:
            try:
                wb.close()
            except Exception:
                pass

    def ensure_anti_detection_section(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群に
        【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】セクションが無い場合、
        5項目（画面表示・同時稼働ガード・ステルス環境整合・起動時ウォームアップ・待機中ウォームアップ）を
        安全に自動追記・アップグレードする。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
            from openpyxl.worksheet.datavalidation import DataValidation

            wb = openpyxl.load_workbook(target_path)
            common_sheet = self._find_common_settings_sheet_from_wb(wb)
            target_sheets = [common_sheet] if common_sheet is not None else self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            thin = Side(style="thin", color="94A3B8")
            border_std = Border(top=thin, left=thin, bottom=thin, right=thin)
            indigo_side = Side(style="thin", color="312E81")
            border_sec = Border(top=indigo_side, left=indigo_side, bottom=indigo_side, right=indigo_side)

            rows_def = [
                (
                    "show_browser",
                    "画面表示(1=ON/0=OFF)",
                    "ブラウザ画面を表示して操作する設定です。1=ON: 通常のChrome画面を表示（人間らしい操作に見え、Bot検知・再ログイン要求対策に推奨） / 0=OFF: 画面を出さず裏で動作（軽量ですが検知リスクが上がります）",
                    "EEF2FF",
                ),
                (
                    "simultaneous_guard",
                    "同時稼働ガード(1=ON/0=OFF)",
                    "同じアカウントの二重起動・他PCとの同時稼働を防ぐ機能です。1=ON: 同一PCでの重複起動や共有フォルダ経由の別PC同時ログインを自動ブロックし、強制ログアウトやロックを防止 / 0=OFF: 競合チェックを行わず起動",
                    "EEF2FF",
                ),
                (
                    "stealth_env_guard",
                    "ステルス・環境整合(1=ON/0=OFF)",
                    "X側の自動化検知・環境不一致ログアウトを防ぐ保護機能です。1=ON: タイムゾーンを日本(Asia/Tokyo)に固定し、WebDriver痕跡隠し・WebRTCのIP漏れ防止・アカウントごとの自然な画面サイズ維持を実施 / 0=OFF: 標準ブラウザのまま動作",
                    "EEF2FF",
                ),
                (
                    "startup_warmup",
                    "起動時ウォームアップ(1=ON/0=OFF)",
                    "アプリ（ブラウザ）起動・アカウント切替直後にホームタイムラインを人間のように閲覧・スクロールする慣らし運転機能です（通常約5〜8秒／別PC移行ZIP直後は約10〜15秒）。1=ON: 起動直後に自動でタイムライン閲覧し、いきなりDM/リプを連発することによる検知・再ログイン要求を防止（推奨） / 0=OFF: 起動時の閲覧をスキップ",
                    "FFFBEB",
                ),
                (
                    "wait_warmup",
                    "待機中ウォームアップ(1=ON/0=OFF)",
                    "ターゲット間のランダム待機中（8秒以上の待機時）にホームタイムラインを自然に閲覧・スクロールする慣らし運転機能です。1=ON: 待機時間を増やさず本来の待機枠の中でタイムラインを閲覧し、人間らしい操作リズムを維持（推奨） / 0=OFF: 待機中は画面を動かさず待機のみ実施",
                    "FFFBEB",
                ),
            ]

            def _to_on_off(raw_v) -> str:
                b = normalize_tri_state_bool(raw_v)
                return "0=OFF" if b is False else "1=ON"

            any_updated = False
            for op_sheet in target_sheets:
                existing_rows = {}
                sec_row_found = None
                hdr_row_found = None
                has_legacy_gui_sync = False
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    c1 = str(op_sheet.cell(row=r_idx, column=2).value or "").strip()
                    c2 = str(op_sheet.cell(row=r_idx, column=3).value or "").strip()
                    c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if "GUI連動" in c0 or "GUI連動" in c1 or "GUI連動" in c2 or "個別上書き可" in c0:
                        has_legacy_gui_sync = True
                    if "検知・ログアウト対策" in c0:
                        sec_row_found = r_idx
                    elif "検知対策項目" in c0:
                        hdr_row_found = r_idx
                    elif "画面表示" in c0_clean or "showbrowser" in c0_clean:
                        existing_rows["show_browser"] = r_idx
                    elif any(m in c0_clean for m in ["同時稼働ガード", "同時起動ガード", "重複ガード"]):
                        existing_rows["simultaneous_guard"] = r_idx
                    elif any(m in c0_clean for m in ["ステルス", "環境整合"]):
                        existing_rows["stealth_env_guard"] = r_idx
                    elif any(m in c0_clean for m in ["起動時ウォームアップ", "アプリ起動時ウォームアップ", "初回起動時ウォームアップ", "startupwarmup"]):
                        existing_rows["startup_warmup"] = r_idx
                    elif any(m in c0_clean for m in ["待機中ウォームアップ", "待機ウォームアップ", "waitwarmup"]):
                        existing_rows["wait_warmup"] = r_idx
                    elif any(m in c0_clean for m in ["ウォームアップ", "慣らし運転", "warmup"]):
                        existing_rows["warmup_mode"] = r_idx

                required_keys = ("show_browser", "simultaneous_guard", "stealth_env_guard", "startup_warmup", "wait_warmup")
                if not has_legacy_gui_sync and all(k in existing_rows for k in required_keys):
                    continue

                def _write_anti_detection_block(sec_row: int, hdr_row: int, data_start: int, val_map: dict):
                    op_sheet.row_dimensions[sec_row].height = 26
                    op_sheet.cell(row=sec_row, column=1, value="【検知・ログアウト対策設定（ブラウザ環境＆ウォームアップ）】")
                    for c_idx in range(1, 12):
                        cell = op_sheet.cell(row=sec_row, column=c_idx)
                        cell.fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        cell.border = border_sec

                    hdr_defs = [
                        (1, "検知対策項目", "1E1B4B", "left"),
                        (2, "設定値 (1=ON/0=OFF)", "3730A3", "right"),
                        (3, "機能の説明・動作仕様", "475569", "left"),
                    ]
                    op_sheet.row_dimensions[hdr_row].height = 26
                    op_sheet.merge_cells(start_row=hdr_row, start_column=3, end_row=hdr_row, end_column=11)
                    for col_i, h_lbl, h_fill, h_align in hdr_defs:
                        cell = op_sheet.cell(row=hdr_row, column=col_i, value=h_lbl)
                        cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal=h_align, vertical="center")
                        cell.border = border_std
                    for c_idx in range(4, 12):
                        cell = op_sheet.cell(row=hdr_row, column=c_idx)
                        cell.value = None
                        cell.fill = PatternFill(start_color="475569", end_color="475569", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.border = border_std

                    dv = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=False)
                    op_sheet.add_data_validation(dv)
                    for r_off, (key, k_lbl, d_val, v_fill) in enumerate(rows_def):
                        r_num = data_start + r_off
                        op_sheet.row_dimensions[r_num].height = 50
                        op_sheet.merge_cells(start_row=r_num, start_column=3, end_row=r_num, end_column=11)
                        c1 = op_sheet.cell(row=r_num, column=1, value=k_lbl)
                        c1.fill = PatternFill(start_color="E0E7FF", end_color="E0E7FF", fill_type="solid")
                        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="1E1B4B")
                        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c1.border = border_std

                        c2 = op_sheet.cell(row=r_num, column=2, value=val_map.get(key, "1=ON"))
                        c2.fill = PatternFill(start_color=v_fill, end_color=v_fill, fill_type="solid")
                        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                        c2.alignment = Alignment(horizontal="right", vertical="center")
                        c2.border = border_std
                        dv.add(c2)

                        c3 = op_sheet.cell(row=r_num, column=3, value=d_val)
                        c3.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                        c3.font = Font(name="Meiryo UI", size=10, bold=False, color="475569")
                        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c3.border = border_std
                        for c_idx in range(4, 12):
                            cc = op_sheet.cell(row=r_num, column=c_idx)
                            cc.value = None
                            cc.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                            cc.border = border_std

                if existing_rows or sec_row_found or hdr_row_found:
                    val_map = {}
                    for k in ("show_browser", "simultaneous_guard", "stealth_env_guard"):
                        if k in existing_rows:
                            val_map[k] = _to_on_off(op_sheet.cell(row=existing_rows[k], column=2).value)
                        else:
                            val_map[k] = "1=ON"

                    legacy_wu = ""
                    if "warmup_mode" in existing_rows:
                        legacy_wu = normalize_warmup_mode_excel(op_sheet.cell(row=existing_rows["warmup_mode"], column=2).value)

                    if "startup_warmup" in existing_rows:
                        val_map["startup_warmup"] = _to_on_off(op_sheet.cell(row=existing_rows["startup_warmup"], column=2).value)
                    elif legacy_wu in ("off", "wait_only", "migration"):
                        val_map["startup_warmup"] = "0=OFF"
                    else:
                        val_map["startup_warmup"] = "1=ON"

                    if "wait_warmup" in existing_rows:
                        val_map["wait_warmup"] = _to_on_off(op_sheet.cell(row=existing_rows["wait_warmup"], column=2).value)
                    elif legacy_wu in ("off", "startup_only", "migration"):
                        val_map["wait_warmup"] = "0=OFF"
                    else:
                        val_map["wait_warmup"] = "1=ON"

                    ad_row_candidates = [r for r in ([sec_row_found, hdr_row_found] + list(existing_rows.values())) if r]
                    old_min_row = min(ad_row_candidates)
                    old_max_row = max(ad_row_candidates)

                    if sec_row_found:
                        sec_row = sec_row_found
                    elif hdr_row_found:
                        sec_row = max(1, hdr_row_found - 1)
                    else:
                        sec_row = max(1, old_min_row - 2)
                    hdr_row = sec_row + 1
                    data_start = hdr_row + 1
                    new_max_row = data_start + len(rows_def) - 1

                    for m_range in list(op_sheet.merged_cells.ranges):
                        if not (m_range.max_row < sec_row or m_range.min_row > max(old_max_row, new_max_row)):
                            try:
                                op_sheet.unmerge_cells(str(m_range))
                            except Exception:
                                pass

                    has_rows_below = any(
                        any(op_sheet.cell(row=r_i, column=c_i).value not in (None, "") for c_i in range(1, 12))
                        for r_i in range(old_max_row + 1, op_sheet.max_row + 1)
                    )
                    if has_rows_below and new_max_row > old_max_row:
                        op_sheet.insert_rows(old_max_row + 1, amount=(new_max_row - old_max_row))

                    _write_anti_detection_block(sec_row, hdr_row, data_start, val_map)
                    any_updated = True
                    continue

                last_row = 0
                for r_idx in range(1, op_sheet.max_row + 1):
                    if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                        last_row = r_idx

                spacer_row = last_row + 1
                sec_row = spacer_row + 1
                hdr_row = sec_row + 1
                data_start = hdr_row + 1

                op_sheet.row_dimensions[spacer_row].height = 12
                _write_anti_detection_block(sec_row, hdr_row, data_start, {})
                any_updated = True

            if any_updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return any_updated
        except PermissionError:
            return False
        except Exception:
            return False

    def ensure_skip_behavior_section(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群に
        【AI生成・スキップ時動作設定】セクション（6項目）が無い・不足している場合に安全追記/更新する。
        Excel編集中(PermissionError)の場合は安全にスキップする。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
            from openpyxl.worksheet.datavalidation import DataValidation

            wb = self._safe_load_workbook(target_path, read_only=False)
            if self._find_ai_detail_sheet_from_wb(wb) is not None:
                wb.close()
                return False
            target_sheets = self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            thin_std = Side(border_style="thin", color="94A3B8")
            border_std = Border(left=thin_std, right=thin_std, top=thin_std, bottom=thin_std)
            thin_sec = Side(border_style="thin", color="92400E")
            border_sec = Border(left=thin_sec, right=thin_sec, top=thin_sec, bottom=thin_sec)

            d_sb = _default_skip_behavior_settings()
            rows_def = [
                (
                    "retry_same_ai_enabled",
                    "生成不可時・同一AI再試行(1=ON/0=OFF)",
                    "AIが生成拒否・空欄・エラーを返した際、スキップ前に同じAIへ再送信するか設定します。1=ON: 下の「同一AI再試行回数」まで再試行して不可ならスキップ（推奨） / 0=OFF: 再試行せず1回で即スキップ",
                    "FEF3C7",
                    True,
                ),
                (
                    "retry_same_ai_count",
                    "同一AI再試行回数(回)",
                    "上の「同一AI再試行」が1=ONの時、同じAIへ最大何回まで文章を投げて生成できなければスキップするか指定します（初期値: 3回 / 3回連続で生成不可の場合のみスキップ）",
                    "FFFBEB",
                    False,
                ),
                (
                    "skip_wait_min_minutes",
                    "スキップ時待機時間最小(分)",
                    "ターゲットをスキップした後に次のターゲットへ進むまでの最短待機時間（分単位）です。0=待機なしで即次へ（例: 1〜3分なら「1」を入力 / 小数0.5分=30秒も指定可）",
                    "FFFBEB",
                    False,
                ),
                (
                    "skip_wait_max_minutes",
                    "スキップ時待機時間最大(分)",
                    "ターゲットをスキップした後に次のターゲットへ進むまでの最長待機時間（分単位）です。最小〜最大の間でランダム待機します（最小・最大とも0なら待機なしで即次へ）",
                    "FFFBEB",
                    False,
                ),
                (
                    "record_db_on_skip",
                    "スキップ時DB登録(1=ON/0=OFF)",
                    "ターゲットをスキップした際、重複防止DBへ履歴登録するか指定します。0=OFF: DB登録しない（初期値・次回以降も対象として再試行可） / 1=ON: スキップ対象もDB登録して以後の巡回から除外",
                    "FEF3C7",
                    True,
                ),
                (
                    "ai_output_ng_check_enabled",
                    "AI出力NG語句チェック(1=ON/0=OFF)",
                    "AIが生成した文章に「AI出力NG語句」シートで有効(1=ON)になっている語句が含まれていた場合、送信せずスキップします（同一AI再試行ON時は指定回数再試行後にスキップ）。",
                    "FEE2E2",
                    True,
                ),
            ]
            required_keys = (
                "retry_same_ai_enabled",
                "retry_same_ai_count",
                "skip_wait_min_minutes",
                "skip_wait_max_minutes",
                "record_db_on_skip",
                "ai_output_ng_check_enabled",
            )

            any_updated = False
            for op_sheet in target_sheets:
                existing_rows = {}
                sec_row_found = None
                hdr_row_found = None
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if c0.startswith("【") and ("スキップ時動作設定" in c0 or "再試行回数" in c0):
                        sec_row_found = r_idx
                    elif c0_clean in ("スキップ・再試行項目",):
                        hdr_row_found = r_idx
                    elif any(m in col0 for m in ["生成不可時", "同一ai再試行回数", "同一ai再試行", "retrysameai"] for col0 in [c0_clean]):
                        if "回数" in c0_clean or "count" in c0_clean:
                            existing_rows["retry_same_ai_count"] = r_idx
                        else:
                            existing_rows["retry_same_ai_enabled"] = r_idx
                    elif any(m in c0_clean for m in ["スキップ時待機時間最小", "スキップ時待機最小", "スキップ待機最小", "skipwaitmin"]):
                        existing_rows["skip_wait_min_minutes"] = r_idx
                    elif any(m in c0_clean for m in ["スキップ時待機時間最大", "スキップ時待機最大", "スキップ待機最大", "skipwaitmax"]):
                        existing_rows["skip_wait_max_minutes"] = r_idx
                    elif any(m in c0_clean for m in ["スキップ時db登録", "スキップ時データベース登録", "スキップdb登録", "recorddbonskip"]):
                        existing_rows["record_db_on_skip"] = r_idx
                    elif any(m in c0_clean for m in ["ai出力ng語句チェック", "ai出力ngチェック", "出力ng語句チェック", "aioutputngcheck"]):
                        existing_rows["ai_output_ng_check_enabled"] = r_idx

                if all(k in existing_rows for k in required_keys):
                    continue

                val_map = {
                    "retry_same_ai_enabled": "1=ON" if d_sb["retry_same_ai_enabled"] else "0=OFF",
                    "retry_same_ai_count": int(d_sb["retry_same_ai_count"]),
                    "skip_wait_min_minutes": float(d_sb["skip_wait_min_minutes"]),
                    "skip_wait_max_minutes": float(d_sb["skip_wait_max_minutes"]),
                    "record_db_on_skip": "1=ON" if d_sb["record_db_on_skip"] else "0=OFF",
                    "ai_output_ng_check_enabled": "1=ON" if d_sb.get("ai_output_ng_check_enabled", True) else "0=OFF",
                }
                if "retry_same_ai_enabled" in existing_rows:
                    b_sr = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["retry_same_ai_enabled"], column=2).value)
                    if b_sr is not None:
                        val_map["retry_same_ai_enabled"] = "1=ON" if b_sr else "0=OFF"
                if "retry_same_ai_count" in existing_rows:
                    raw_c = str(op_sheet.cell(row=existing_rows["retry_same_ai_count"], column=2).value or "").translate(_FULLWIDTH_TRANS)
                    m_c = re.search(r'(\d+)', raw_c)
                    if m_c:
                        val_map["retry_same_ai_count"] = max(1, int(m_c.group(1)))
                if "skip_wait_min_minutes" in existing_rows:
                    val_map["skip_wait_min_minutes"] = _parse_float_minutes(op_sheet.cell(row=existing_rows["skip_wait_min_minutes"], column=2).value, 0.0)
                if "skip_wait_max_minutes" in existing_rows:
                    val_map["skip_wait_max_minutes"] = _parse_float_minutes(op_sheet.cell(row=existing_rows["skip_wait_max_minutes"], column=2).value, 0.0)
                if "record_db_on_skip" in existing_rows:
                    b_db = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["record_db_on_skip"], column=2).value)
                    if b_db is not None:
                        val_map["record_db_on_skip"] = "1=ON" if b_db else "0=OFF"
                if "ai_output_ng_check_enabled" in existing_rows:
                    b_ngc = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["ai_output_ng_check_enabled"], column=2).value)
                    if b_ngc is not None:
                        val_map["ai_output_ng_check_enabled"] = "1=ON" if b_ngc else "0=OFF"

                def _write_skip_behavior_block(sec_row: int, hdr_row: int, data_start: int):
                    op_sheet.row_dimensions[sec_row].height = 26
                    op_sheet.cell(row=sec_row, column=1, value="【AI生成・スキップ時動作設定（再試行回数・スキップ時待機時間・DB登録）】")
                    for c_idx in range(1, 12):
                        cell = op_sheet.cell(row=sec_row, column=c_idx)
                        cell.fill = PatternFill(start_color="92400E", end_color="92400E", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        cell.border = border_sec

                    hdr_defs = [
                        (1, "スキップ・再試行項目", "78350F", "left"),
                        (2, "設定値", "B45309", "right"),
                        (3, "機能の説明・動作仕様", "475569", "left"),
                    ]
                    op_sheet.row_dimensions[hdr_row].height = 26
                    op_sheet.merge_cells(start_row=hdr_row, start_column=3, end_row=hdr_row, end_column=11)
                    for col_i, h_lbl, h_fill, h_align in hdr_defs:
                        cell = op_sheet.cell(row=hdr_row, column=col_i, value=h_lbl)
                        cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal=h_align, vertical="center")
                        cell.border = border_std
                    for c_idx in range(4, 12):
                        cell = op_sheet.cell(row=hdr_row, column=c_idx)
                        cell.value = None
                        cell.fill = PatternFill(start_color="475569", end_color="475569", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.border = border_std

                    dv = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=False)
                    op_sheet.add_data_validation(dv)
                    for r_off, (key, k_lbl, d_val, v_fill, is_onoff) in enumerate(rows_def):
                        r_num = data_start + r_off
                        op_sheet.row_dimensions[r_num].height = 38
                        op_sheet.merge_cells(start_row=r_num, start_column=3, end_row=r_num, end_column=11)
                        c1 = op_sheet.cell(row=r_num, column=1, value=k_lbl)
                        c1.fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
                        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="78350F")
                        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c1.border = border_std

                        c2 = op_sheet.cell(row=r_num, column=2, value=val_map.get(key))
                        c2.fill = PatternFill(start_color=v_fill, end_color=v_fill, fill_type="solid")
                        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                        c2.alignment = Alignment(horizontal="right", vertical="center")
                        c2.border = border_std
                        if is_onoff:
                            dv.add(c2)

                        c3 = op_sheet.cell(row=r_num, column=3, value=d_val)
                        c3.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                        c3.font = Font(name="Meiryo UI", size=10, bold=False, color="475569")
                        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c3.border = border_std
                        for c_idx in range(4, 12):
                            cc = op_sheet.cell(row=r_num, column=c_idx)
                            cc.value = None
                            cc.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                            cc.border = border_std

                if existing_rows or sec_row_found or hdr_row_found:
                    candidates = [r for r in ([sec_row_found, hdr_row_found] + list(existing_rows.values())) if r]
                    old_min_row = min(candidates)
                    old_max_row = max(candidates)
                    if sec_row_found:
                        sec_row = sec_row_found
                    elif hdr_row_found:
                        sec_row = max(1, hdr_row_found - 1)
                    else:
                        sec_row = max(1, old_min_row - 2)
                    hdr_row = sec_row + 1
                    data_start = hdr_row + 1
                    new_max_row = data_start + len(rows_def) - 1

                    for m_range in list(op_sheet.merged_cells.ranges):
                        if not (m_range.max_row < sec_row or m_range.min_row > max(old_max_row, new_max_row)):
                            try:
                                op_sheet.unmerge_cells(str(m_range))
                            except Exception:
                                pass

                    has_rows_below = any(
                        any(op_sheet.cell(row=r_i, column=c_i).value not in (None, "") for c_i in range(1, 12))
                        for r_i in range(old_max_row + 1, op_sheet.max_row + 1)
                    )
                    if has_rows_below and new_max_row > old_max_row:
                        op_sheet.insert_rows(old_max_row + 1, amount=(new_max_row - old_max_row))

                    _write_skip_behavior_block(sec_row, hdr_row, data_start)
                    any_updated = True
                    continue

                last_row = 0
                for r_idx in range(1, op_sheet.max_row + 1):
                    if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                        last_row = r_idx

                spacer_row = last_row + 1
                sec_row = spacer_row + 1
                hdr_row = sec_row + 1
                data_start = hdr_row + 1

                op_sheet.row_dimensions[spacer_row].height = 12
                _write_skip_behavior_block(sec_row, hdr_row, data_start)
                any_updated = True

            if any_updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return True
        except PermissionError:
            return False
        except Exception:
            return False

    def ensure_safety_guard_section(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群に
        【凍結・スパム判定回避 高度ガード設定（レート制限即停止・寄り道行動・文面重複回避）】セクション（4項目）
        が無い・不足している場合に安全追記/更新する。
        Excel編集中(PermissionError)の場合は安全にスキップする。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
            from openpyxl.worksheet.datavalidation import DataValidation

            wb = self._safe_load_workbook(target_path, read_only=False)
            common_sheet = self._find_common_settings_sheet_from_wb(wb)
            target_sheets = [common_sheet] if common_sheet is not None else self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            thin_std = Side(border_style="thin", color="94A3B8")
            border_std = Border(left=thin_std, right=thin_std, top=thin_std, bottom=thin_std)
            thin_sec = Side(border_style="thin", color="0F766E")
            border_sec = Border(left=thin_sec, right=thin_sec, top=thin_sec, bottom=thin_sec)

            d_sg = _default_safety_guard_settings()
            rows_def = [
                (
                    "rate_limit_immediate_stop",
                    "制限・429検知時・即座停止(1=ON/0=OFF)",
                    "X上で「1日の上限に達しました」「送信できませんでした」「操作が制限されています」または裏側のHTTP 429が1回でも検知された際、即座にそのアカウントを停止し長期クールダウンへ退避します（推奨: 1=ON）。",
                    "CCFBF1",
                    True,
                ),
                (
                    "rate_limit_cooldown_hours",
                    "制限検知時の待機時間(時間/0=当日停止)",
                    "上の即座停止がON時に自動クールダウンさせる待機時間（時間単位の数値指定。例: 6=6時間待機 / 12=12時間待機 / 24=24時間待機 / 0=当日停止[翌日0:15〜0:45頃まで休止・最短2h保護]）。",
                    "F0FDFA",
                    False,
                ),
                (
                    "organic_browsing_enabled",
                    "人間らしい閲覧・寄り道行動(1=ON/0=OFF)",
                    "「開く→即DM/リプ→即次」の営業一直線パターンを消すため、プロフ/投稿前の一拍閲覧スクロールと、3〜5件ごとのホームTL・通知・通常ポストスレッド等の自然な寄り道閲覧を挟みます（推奨: 1=ON）。",
                    "CCFBF1",
                    True,
                ),
                (
                    "duplicate_text_guard_enabled",
                    "送信文面重複チェック・自動変化(1=ON/0=OFF)",
                    "アカウントの直近送信済み文面（最新15件）と類似度が高い場合、AI再生成での表現変化や定型文の挨拶・語尾・句読点の自然バリエーションを適用してスパム判定を回避します（推奨: 1=ON）。",
                    "CCFBF1",
                    True,
                ),
                (
                    "shadowban_check_enabled",
                    "起動時シャドウバンチェック(1=ON/0=OFF)",
                    "アカウント起動ごとに shadowbanradar.com/ja でIDを自動検査し、シャドウバン検知時はリプライ・いいね・フォロー（＆引用RT）を停止→既存ポスト/リプライ全削除→復旧要請ポストを投稿して下の指定日数放置します（※DMモードON時はDMのみ継続送信）。",
                    "CCFBF1",
                    True,
                ),
                (
                    "shadowban_cooldown_days",
                    "シャドウバン検知時の放置日数(日)",
                    "上のチェックでシャドウバン検知時、全削除＆復旧要請ポスト投稿後にリプライ・いいね・フォローを休止して放置する日数（既定: 7日 / 0=当日のみ停止解除後も即時再判定）。DMモードON時は休止中もDMのみ送ります。",
                    "F0FDFA",
                    False,
                ),
            ]
            required_keys = (
                "rate_limit_immediate_stop",
                "rate_limit_cooldown_hours",
                "organic_browsing_enabled",
                "duplicate_text_guard_enabled",
                "shadowban_check_enabled",
                "shadowban_cooldown_days",
            )

            any_updated = False
            for op_sheet in target_sheets:
                existing_rows = {}
                sec_row_found = None
                hdr_row_found = None
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if c0.startswith("【") and ("高度ガード設定" in c0 or "レート制限即停止" in c0 or "スパム判定回避" in c0):
                        sec_row_found = r_idx
                    elif c0_clean in ("高度凍結回避項目",):
                        hdr_row_found = r_idx
                    elif any(m in c0_clean for m in ["制限・429検知時", "429検知", "レート制限即停止", "制限即停止", "即座停止", "ratelimitimmediatestop"]):
                        existing_rows["rate_limit_immediate_stop"] = r_idx
                    elif any(m in c0_clean for m in ["制限検知時の待機時間", "制限時待機時間", "クールダウン時間", "0=当日停止", "ratelimitcooldownhours"]):
                        existing_rows["rate_limit_cooldown_hours"] = r_idx
                    elif any(m in c0_clean for m in ["人間らしい閲覧・寄り道行動", "寄り道行動", "人間らしい閲覧", "organicbrowsing"]):
                        existing_rows["organic_browsing_enabled"] = r_idx
                    elif any(m in c0_clean for m in ["送信文面重複チェック", "文面重複チェック", "文面重複", "重複チェック", "duplicatetextguard"]):
                        existing_rows["duplicate_text_guard_enabled"] = r_idx
                    elif any(m in c0_clean for m in ["起動時シャドウバンチェック", "シャドウバンチェック", "shadowbancheck"]):
                        existing_rows["shadowban_check_enabled"] = r_idx
                    elif any(m in c0_clean for m in ["シャドウバン検知時の放置日数", "シャドウバン放置日数", "放置日数", "shadowbancooldowndays"]):
                        existing_rows["shadowban_cooldown_days"] = r_idx

                if all(k in existing_rows for k in required_keys):
                    continue

                val_map = {
                    "rate_limit_immediate_stop": "1=ON" if d_sg["rate_limit_immediate_stop"] else "0=OFF",
                    "rate_limit_cooldown_hours": float(d_sg["rate_limit_cooldown_hours"]),
                    "organic_browsing_enabled": "1=ON" if d_sg["organic_browsing_enabled"] else "0=OFF",
                    "duplicate_text_guard_enabled": "1=ON" if d_sg["duplicate_text_guard_enabled"] else "0=OFF",
                    "shadowban_check_enabled": "1=ON" if d_sg["shadowban_check_enabled"] else "0=OFF",
                    "shadowban_cooldown_days": float(d_sg["shadowban_cooldown_days"]),
                }
                if "rate_limit_immediate_stop" in existing_rows:
                    b_rl = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["rate_limit_immediate_stop"], column=2).value)
                    if b_rl is not None:
                        val_map["rate_limit_immediate_stop"] = "1=ON" if b_rl else "0=OFF"
                if "rate_limit_cooldown_hours" in existing_rows:
                    val_map["rate_limit_cooldown_hours"] = _parse_float_hours(op_sheet.cell(row=existing_rows["rate_limit_cooldown_hours"], column=2).value, 12.0)
                if "organic_browsing_enabled" in existing_rows:
                    b_ob = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["organic_browsing_enabled"], column=2).value)
                    if b_ob is not None:
                        val_map["organic_browsing_enabled"] = "1=ON" if b_ob else "0=OFF"
                if "duplicate_text_guard_enabled" in existing_rows:
                    b_dt = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["duplicate_text_guard_enabled"], column=2).value)
                    if b_dt is not None:
                        val_map["duplicate_text_guard_enabled"] = "1=ON" if b_dt else "0=OFF"
                if "shadowban_check_enabled" in existing_rows:
                    b_sb = normalize_tri_state_bool(op_sheet.cell(row=existing_rows["shadowban_check_enabled"], column=2).value)
                    if b_sb is not None:
                        val_map["shadowban_check_enabled"] = "1=ON" if b_sb else "0=OFF"
                if "shadowban_cooldown_days" in existing_rows:
                    val_map["shadowban_cooldown_days"] = _parse_float_days(op_sheet.cell(row=existing_rows["shadowban_cooldown_days"], column=2).value, 7.0)

                def _write_safety_guard_block(sec_row: int, hdr_row: int, data_start: int):
                    op_sheet.row_dimensions[sec_row].height = 26
                    op_sheet.cell(row=sec_row, column=1, value="【凍結・スパム判定回避 高度ガード設定（レート制限即停止・寄り道行動・文面重複回避・シャドウバン監視）】")
                    for c_idx in range(1, 12):
                        cell = op_sheet.cell(row=sec_row, column=c_idx)
                        cell.fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        cell.border = border_sec

                    hdr_defs = [
                        (1, "高度凍結回避項目", "134E4A", "left"),
                        (2, "設定値", "0D9488", "right"),
                        (3, "機能の説明・動作仕様", "475569", "left"),
                    ]
                    op_sheet.row_dimensions[hdr_row].height = 26
                    op_sheet.merge_cells(start_row=hdr_row, start_column=3, end_row=hdr_row, end_column=11)
                    for col_i, h_lbl, h_fill, h_align in hdr_defs:
                        cell = op_sheet.cell(row=hdr_row, column=col_i, value=h_lbl)
                        cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal=h_align, vertical="center")
                        cell.border = border_std
                    for c_idx in range(4, 12):
                        cell = op_sheet.cell(row=hdr_row, column=c_idx)
                        cell.value = None
                        cell.fill = PatternFill(start_color="475569", end_color="475569", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.border = border_std

                    dv = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=False)
                    op_sheet.add_data_validation(dv)
                    for r_off, (key, k_lbl, d_val, v_fill, is_onoff) in enumerate(rows_def):
                        r_num = data_start + r_off
                        op_sheet.row_dimensions[r_num].height = 42
                        op_sheet.merge_cells(start_row=r_num, start_column=3, end_row=r_num, end_column=11)
                        c1 = op_sheet.cell(row=r_num, column=1, value=k_lbl)
                        c1.fill = PatternFill(start_color="CCFBF1", end_color="CCFBF1", fill_type="solid")
                        c1.font = Font(name="Meiryo UI", size=10, bold=True, color="134E4A")
                        c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c1.border = border_std

                        raw_v = val_map.get(key)
                        if key in ("rate_limit_cooldown_hours", "shadowban_cooldown_days") and isinstance(raw_v, float) and raw_v.is_integer():
                            raw_v = int(raw_v)
                        c2 = op_sheet.cell(row=r_num, column=2, value=raw_v)
                        c2.fill = PatternFill(start_color=v_fill, end_color=v_fill, fill_type="solid")
                        c2.font = Font(name="Meiryo UI", size=10, bold=True, color="0F172A")
                        c2.alignment = Alignment(horizontal="right", vertical="center")
                        c2.border = border_std
                        if is_onoff:
                            dv.add(c2)

                        c3 = op_sheet.cell(row=r_num, column=3, value=d_val)
                        c3.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                        c3.font = Font(name="Meiryo UI", size=10, bold=False, color="475569")
                        c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                        c3.border = border_std
                        for c_idx in range(4, 12):
                            cc = op_sheet.cell(row=r_num, column=c_idx)
                            cc.value = None
                            cc.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                            cc.border = border_std

                if existing_rows or sec_row_found or hdr_row_found:
                    candidates = [r for r in ([sec_row_found, hdr_row_found] + list(existing_rows.values())) if r]
                    old_min_row = min(candidates)
                    old_max_row = max(candidates)
                    if sec_row_found:
                        sec_row = sec_row_found
                    elif hdr_row_found:
                        sec_row = max(1, hdr_row_found - 1)
                    else:
                        sec_row = max(1, old_min_row - 2)
                    hdr_row = sec_row + 1
                    data_start = hdr_row + 1
                    new_max_row = data_start + len(rows_def) - 1

                    for m_range in list(op_sheet.merged_cells.ranges):
                        if not (m_range.max_row < sec_row or m_range.min_row > max(old_max_row, new_max_row)):
                            try:
                                op_sheet.unmerge_cells(str(m_range))
                            except Exception:
                                pass

                    has_rows_below = any(
                        any(op_sheet.cell(row=r_i, column=c_i).value not in (None, "") for c_i in range(1, 12))
                        for r_i in range(old_max_row + 1, op_sheet.max_row + 1)
                    )
                    if has_rows_below and new_max_row > old_max_row:
                        op_sheet.insert_rows(old_max_row + 1, amount=(new_max_row - old_max_row))

                    _write_safety_guard_block(sec_row, hdr_row, data_start)
                    any_updated = True
                    continue

                ng_sec_row = None
                for r_idx in range(1, op_sheet.max_row + 1):
                    c0_ng = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    if c0_ng.startswith("【") and "ai出力ng" in c0_ng.lower():
                        ng_sec_row = r_idx
                        break

                if ng_sec_row is not None:
                    need_rows = 3 + len(rows_def)
                    for m_range in list(op_sheet.merged_cells.ranges):
                        if m_range.max_row >= ng_sec_row:
                            try:
                                op_sheet.unmerge_cells(str(m_range))
                            except Exception:
                                pass
                    op_sheet.insert_rows(ng_sec_row, amount=need_rows)
                    spacer_row = ng_sec_row
                    sec_row = ng_sec_row + 1
                    hdr_row = sec_row + 1
                    data_start = hdr_row + 1
                else:
                    last_row = 0
                    for r_idx in range(1, op_sheet.max_row + 1):
                        if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                            last_row = r_idx

                    spacer_row = last_row + 1
                    sec_row = spacer_row + 1
                    hdr_row = sec_row + 1
                    data_start = hdr_row + 1

                op_sheet.row_dimensions[spacer_row].height = 12
                _write_safety_guard_block(sec_row, hdr_row, data_start)
                any_updated = True

            if any_updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return True
        except PermissionError:
            return False
        except Exception:
            return False

    def ensure_ai_engine_notes(self, target_path: str, action_type: str = "") -> bool:
        """
        既存の「<アカウント名>.xlsx」の動作設定シート群にあるAIエンジン関連のラベル・説明欄に
        旧表記（talkai 等）が残っている場合のみ、①/②グループ説明文へ安全更新する（B列のユーザー設定値は変更しない）。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            wb = self._safe_load_workbook(target_path, read_only=False)
            target_sheets = self._get_operation_sheets_from_wb(wb, action_type=action_type)
            if not target_sheets:
                wb.close()
                return False

            updated = False
            for op_sheet in target_sheets:
                for r_idx in range(1, min(op_sheet.max_row + 1, 55)):
                    c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                    c2 = str(op_sheet.cell(row=r_idx, column=3).value or "").strip()
                    c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if c0.startswith("【") and "aiプロンプト" in c0_clean:
                        break
                    if "aiエンジン" in c0_clean and ("talkai" in c0.lower() or "talkai" in c2.lower() or "①不要" not in c0):
                        op_sheet.cell(row=r_idx, column=1).value = (
                            "AIエンジン(①不要:duckai/gemini/venice/plai/deepai/copilot/pollinations"
                            " | ②他:groq/chatgpt/grok/claude/perplexity/deepseek/qwen/mistral/openrouter/ollama/lmstudio/chrome_builtin)"
                        )
                        op_sheet.cell(row=r_idx, column=3).value = (
                            "①ログイン・API不要(7種): duckai→gemini→venice→plai→deepai→copilot→pollinations / "
                            "②その他(13種・API設定済/ローカル起動中/開いているタブのみ対象): "
                            "groq→gemini→chatgpt→grok→claude→perplexity→deepseek→qwen→mistral→openrouter→ollama→lmstudio→chrome_builtin"
                        )
                        updated = True
                    elif any(m in c0_clean for m in ["aiフォールバック", "フォールバック", "切替ai"]) and (
                        "talkai" in c2.lower() or "①→②" not in c0
                    ):
                        op_sheet.cell(row=r_idx, column=1).value = "AIフォールバック候補(空欄=①→②自動切替/off=切替なし)"
                        op_sheet.cell(row=r_idx, column=3).value = (
                            "空欄=①(duckai→gemini→venice→plai→deepai→copilot→pollinations)のあと"
                            "②(APIキー設定済/ローカル起動中/開いているタブのみ)へ自動移行 / カンマ区切りでカスタム指定可 / off=切替なし"
                        )
                        updated = True
                    elif any(m in c0_clean for m in ["メディア読込ブロック", "通信軽量化", "ブロック方式"]) and (
                        "2=安全軽量" not in c0 or "2=安全軽量" not in c2
                    ):
                        op_sheet.cell(row=r_idx, column=1).value = "通信軽量化・ブロック方式(2=安全軽量/1=全遮断/0=通常読込)"
                        cur_b = op_sheet.cell(row=r_idx, column=2).value
                        if cur_b is None or str(cur_b).strip() == "":
                            op_sheet.cell(row=r_idx, column=2).value = "2=安全軽量"
                        op_sheet.cell(row=r_idx, column=3).value = (
                            "2=安全軽量(推奨初期値: タイムラインの画像・動画のみ遮断しWebフォントやUIアイコンは通常読込) / "
                            "1=全遮断(画像・動画・フォントすべて遮断) / 0=通常読込(ブロックなし)"
                        )
                        try:
                            from openpyxl.worksheet.datavalidation import DataValidation
                            dv_m = DataValidation(type="list", formula1='"2=安全軽量,1=全遮断,0=通常読込"', allow_blank=False)
                            op_sheet.add_data_validation(dv_m)
                            dv_m.add(op_sheet.cell(row=r_idx, column=2))
                        except Exception:
                            pass
                        updated = True

            if updated:
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_path)
            wb.close()
            return updated
        except PermissionError:
            return False
        except Exception:
            return False

    def ensure_ai_output_ng_words_sheet(self, target_path: str) -> bool:
        """
        既存の「<アカウント名>.xlsx」に「AI出力NG語句」シートが無い場合のみ、
        初期リスト付きで自動作成する（既にシートが存在する場合は編集・削除内容を保持し上書きしない）。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
            from openpyxl.worksheet.datavalidation import DataValidation

            wb = self._safe_load_workbook(target_path, read_only=False)
            if self._find_common_settings_sheet_from_wb(wb) is not None or self._is_plan2_workbook(wb):
                wb.close()
                return False
            ng_sheet_aliases = {"ai出力ng語句", "ai出力ngワード", "出力ng語句", "出力ngワード", "ng語句", "aing語句"}
            for sname in wb.sheetnames:
                sn_clean = sname.replace(" ", "").replace("　", "").replace("_", "").lower()
                if sn_clean in ng_sheet_aliases:
                    wb.close()
                    return False

            insert_idx = min(4, len(wb.sheetnames))
            ws = wb.create_sheet(title="AI出力NG語句", index=insert_idx)
            ws.sheet_properties.tabColor = "DC2626"
            ws.freeze_panes = "A2"

            ws.column_dimensions["A"].width = 52
            ws.column_dimensions["B"].width = 20
            ws.column_dimensions["C"].width = 42

            thin_hdr = Side(border_style="thin", color="94A3B8")
            border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)
            thin_cell = Side(border_style="thin", color="CBD5E1")
            border_cell = Border(left=thin_cell, right=thin_cell, top=thin_cell, bottom=thin_cell)

            headers = [
                ("NG語句 (AI出力に含まれたらスキップ)", "left"),
                ("有効(1=ON/0=OFF)", "right"),
                ("メモ・備考", "left"),
            ]
            ws.row_dimensions[1].height = 26
            for col_i, (h_text, h_align) in enumerate(headers, start=1):
                c = ws.cell(row=1, column=col_i, value=h_text)
                c.fill = PatternFill(start_color="991B1B", end_color="991B1B", fill_type="solid")
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                c.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
                c.border = border_hdr

            dv = DataValidation(type="list", formula1='"1=ON,0=OFF"', allow_blank=True)
            ws.add_data_validation(dv)

            defaults = _default_ai_output_ng_words()
            total_rows = max(300, len(defaults) + 50)
            for idx_row in range(2, total_rows + 1):
                item = defaults[idx_row - 2] if (idx_row - 2) < len(defaults) else None
                ws.row_dimensions[idx_row].height = 24
                c1 = ws.cell(row=idx_row, column=1, value=item["phrase"] if item else None)
                c1.fill = PatternFill(start_color="FFF1F2", end_color="FFF1F2", fill_type="solid")
                c1.font = Font(name="Meiryo UI", size=10, bold=True, color="1E293B")
                c1.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c1.border = border_cell

                c2 = ws.cell(row=idx_row, column=2, value=("1=ON" if item["enabled"] else "0=OFF") if item else None)
                c2.fill = PatternFill(start_color="FEF2F2", end_color="FEF2F2", fill_type="solid")
                c2.font = Font(name="Meiryo UI", size=10, bold=True, color="1E293B")
                c2.alignment = Alignment(horizontal="right", vertical="center")
                c2.border = border_cell
                dv.add(c2)

                c3 = ws.cell(row=idx_row, column=3, value=item["note"] if item else None)
                c3.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                c3.font = Font(name="Meiryo UI", size=10, bold=False, color="1E293B")
                c3.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c3.border = border_cell

            normalize_workbook_styles(wb, repair_buffer_rows=True)
            wb.save(target_path)
            wb.close()
            return True
        except PermissionError:
            return False
        except Exception:
            return False

    def load_ai_output_ng_words(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「AI出力NG語句」シートから有効なNG語句一覧を読込"""
        ng_sheet_aliases = {"ai出力ng語句", "ai出力ngワード", "出力ng語句", "出力ngワード", "ng語句", "aing語句"}
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        found_any_sheet = False

        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if not os.path.exists(path):
                continue
            try:
                wb = self._safe_load_workbook(path, read_only=True)
                matched_sheet = None
                for sname in wb.sheetnames:
                    sn_clean = sname.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if sn_clean in ng_sheet_aliases:
                        matched_sheet = wb[sname]
                        break
                if matched_sheet is not None:
                    found_any_sheet = True
                    rows = list(matched_sheet.iter_rows(values_only=True))
                    wb.close()

                    phrase_col = 0
                    enabled_col = 1
                    start_row_idx = 0
                    if rows:
                        for r_i, row_v in enumerate(rows[:10]):
                            if not row_v:
                                continue
                            c0_raw = str(row_v[0] or "").strip()
                            if not c0_raw or c0_raw.startswith(("【", "※", "▼", "クイック移動")):
                                continue
                            hdr_cells = [str(c or "").replace(" ", "").replace("　", "").replace("_", "").lower() for c in row_v]
                            is_header = any(
                                any(k in h for k in ("ng語句", "ngワード", "禁止語句", "phrase"))
                                for h in hdr_cells
                            )
                            if is_header:
                                start_row_idx = r_i + 1
                                for ci, h in enumerate(hdr_cells):
                                    if any(k in h for k in ("有効", "enabled", "on/off", "onoff")):
                                        enabled_col = ci
                                    elif any(k in h for k in ("ng語句", "ngワード", "語句", "ワード", "phrase", "word", "禁止語句")):
                                        phrase_col = ci
                                break

                    out: list[str] = []
                    seen_phrases = set()
                    for r in rows[start_row_idx:]:
                        if not r or len(r) <= phrase_col or r[phrase_col] is None:
                            continue
                        phrase = str(r[phrase_col]).strip()
                        if not phrase or phrase.startswith(("【", "※", "▼", "クイック移動")):
                            continue
                        p_hdr_clean = phrase.replace(" ", "").replace("　", "").replace("_", "").lower()
                        if any(p_hdr_clean.startswith(h_p) for h_p in ("ng語句(", "ng語句（", "ngワード(")) or p_hdr_clean in ("ng語句", "ngワード", "禁止語句"):
                            continue
                        if enabled_col is not None and len(r) > enabled_col and r[enabled_col] is not None:
                            en_raw = str(r[enabled_col]).strip()
                            if en_raw:
                                en_bool = normalize_tri_state_bool(en_raw)
                                if en_bool is False:
                                    continue
                        low_p = phrase.lower()
                        if low_p not in seen_phrases:
                            seen_phrases.add(low_p)
                            out.append(phrase)
                    return out
                common_sheet = self._find_common_settings_sheet_from_wb(wb)
                if common_sheet is not None:
                    found_any_sheet = True
                    rows = list(common_sheet.iter_rows(values_only=True))
                    wb.close()
                    ng_hdr_idx = None
                    phrase_col = 0
                    enabled_col = 1
                    for r_i, row_v in enumerate(rows):
                        if not row_v:
                            continue
                        c0_raw = str(row_v[0] or "").strip()
                        if not c0_raw or c0_raw.startswith(("【", "※")):
                            continue
                        hdr_cells = [str(c or "").replace(" ", "").replace("　", "").replace("_", "").lower() for c in row_v]
                        if any(any(k in h for k in ("ng語句", "ngワード", "禁止語句")) for h in hdr_cells):
                            ng_hdr_idx = r_i
                            for ci, h in enumerate(hdr_cells):
                                if any(k in h for k in ("有効", "enabled", "on/off", "onoff")):
                                    enabled_col = ci
                                elif any(k in h for k in ("ng語句", "ngワード", "語句", "ワード", "phrase", "word", "禁止語句")):
                                    phrase_col = ci
                            break
                    if ng_hdr_idx is None:
                        return []
                    out: list[str] = []
                    seen_phrases = set()
                    for r in rows[ng_hdr_idx + 1:]:
                        if not r:
                            continue
                        first_s = str(r[0] or "").strip()
                        if first_s.startswith("【"):
                            break
                        if len(r) <= phrase_col or r[phrase_col] is None:
                            continue
                        phrase = str(r[phrase_col]).strip()
                        if not phrase or phrase.startswith(("【", "※")):
                            continue
                        if enabled_col is not None and len(r) > enabled_col and r[enabled_col] is not None:
                            en_raw = str(r[enabled_col]).strip()
                            if en_raw:
                                en_bool = normalize_tri_state_bool(en_raw)
                                if en_bool is False:
                                    continue
                        low_p = phrase.lower()
                        if low_p not in seen_phrases:
                            seen_phrases.add(low_p)
                            out.append(phrase)
                    return out
                is_p2 = self._is_plan2_workbook(wb)
                wb.close()
                if is_p2:
                    continue
                if path == target_file and os.path.exists(target_file):
                    try:
                        if self.ensure_ai_output_ng_words_sheet(target_file):
                            return [d["phrase"] for d in _default_ai_output_ng_words() if d["enabled"]]
                    except Exception:
                        pass
            except Exception:
                pass

        if not found_any_sheet and target_file and os.path.exists(target_file):
            try:
                self.ensure_ai_output_ng_words_sheet(target_file)
            except Exception:
                pass
        return [d["phrase"] for d in _default_ai_output_ng_words() if d["enabled"]]

    @staticmethod
    def _normalize_fixed_text_mode(v: str) -> str:
        sv = str(v or "").strip().lower()
        if not sv or sv in ("off", "none", "false", "0", "なし", "無効", "不要", "使わない", "挿入しない"):
            return "off"
        if any(t in sv for t in ("ランダム", "乱数", "抽選", "random", "rand")):
            return "random"
        if any(t in sv for t in ("順番", "順", "ローテ", "sequential", "order", "on", "1", "true", "有効", "する")):
            return "sequential"
        return "off"

    @staticmethod
    def _is_fixed_text_meta_row(row) -> bool:
        if not row:
            return True
        c0 = str(row[0] or "").strip()
        if not c0:
            return False
        if c0.startswith(("【", "※", "▼", "クイック移動")):
            return True
        c0_clean = c0.replace(" ", "").replace("　", "").replace("_", "").lower()
        if any(m in c0_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
            return True
        return False

    def _extract_sheet_messages(self, sheet, rows_override: list = None) -> list[str]:
        """シートから登録文章（全文）を確実に抽出。案2縦並び / 統合4シート右側(M〜S列) / バナー/設定行・列順・空行に柔軟対応"""
        raw_rows = list(rows_override) if rows_override is not None else list(sheet.iter_rows(values_only=True))
        if not raw_rows:
            return []

        is_vert = (rows_override is None) and (not _has_right_side_list(sheet)) and self._has_vertical_list_sections(raw_rows)
        if is_vert:
            v_rows = self._extract_vertical_section_rows(raw_rows, ("固定文章",))
            if not v_rows:
                return []
            raw_rows = v_rows

        is_combined = (rows_override is None) and (not is_vert) and (
            _has_right_side_list(sheet)
            or any(
                r and len(r) >= 13 and (
                    str(r[0] or "").strip().startswith("【動作パラメータ")
                    or any(str(c or "").strip() == "固定文章挿入" or str(c or "").strip().startswith("【") for c in r[12:19])
                )
                for r in raw_rows[:6]
            )
        )
        min_col = 12 if is_combined else 0

        def _row_is_meta(r) -> bool:
            if not is_combined:
                return self._is_fixed_text_meta_row(r)
            return self._is_fixed_text_meta_row(r[min_col:] if r and len(r) > min_col else ())

        content_keywords = [
            "dm固定文章", "リプライ固定文章", "引用リツイート固定文章", "引用rt固定文章", "固定文章",
            "dm内容", "リプライ内容", "引用リツイート内容", "引用rt内容",
            "本文", "メッセージ", "内容", "文章", "テキスト", "content", "message", "text", "送信文",
        ]
        title_keywords = [
            "タイトル・メモ", "タイトルメモ", "タイトル", "title", "件名", "見出し",
            "概要", "区分", "カテゴリ", "category", "用途・メモ", "用途メモ", "メモ",
            "id", "no", "番号", "項目",
        ]

        header_idx = None
        target_col = None
        scan_limit = min(len(raw_rows), 10)
        for idx in range(scan_limit):
            row = raw_rows[idx]
            if not row or _row_is_meta(row):
                continue
            header_cells = [str(c or "").strip().lower() for c in row]
            matched_col = None
            has_any_header_kw = False
            fallback_col = None
            for col_idx, h in enumerate(header_cells):
                if col_idx < min_col:
                    continue
                h_clean = h.replace(" ", "").replace("　", "").replace("_", "").replace("(", "").replace(")", "").replace("（", "").replace("）", "")
                if not h_clean:
                    continue
                is_title_like = any(tk.replace("・", "") in h_clean.replace("・", "") for tk in title_keywords)
                is_content_like = any(ck in h_clean for ck in content_keywords)
                if is_content_like or is_title_like:
                    has_any_header_kw = True
                if is_content_like and (not is_title_like or "本文" in h_clean):
                    if matched_col is None:
                        matched_col = col_idx
                elif is_content_like and not any(t in h_clean for t in ("タイトル", "title", "見出し", "メモ", "備考")):
                    if fallback_col is None:
                        fallback_col = col_idx
            if matched_col is None:
                matched_col = fallback_col
            if has_any_header_kw:
                header_idx = idx
                target_col = matched_col
                break

        candidate_rows = raw_rows[header_idx + 1:] if header_idx is not None else raw_rows
        data_rows = [
            r for r in candidate_rows
            if r and len(r) > min_col and any(c is not None and str(c).strip() != "" for c in r[min_col:]) and not _row_is_meta(r)
        ]

        if target_col is None:
            # ヘッダーから特定できない場合、メタ行除外後の各列の平均文字列長を比較して本文列（一番文章が長い列）を判定
            best_col = min_col
            max_len = -1
            if data_rows:
                num_cols = max((len(r) for r in data_rows if r), default=min_col + 1)
                for c in range(min_col, num_cols):
                    col_texts = [str(r[c]).strip() for r in data_rows if r and len(r) > c and r[c] is not None and str(r[c]).strip()]
                    if not col_texts:
                        continue
                    avg_len = sum(len(t) for t in col_texts) / len(col_texts)
                    if avg_len > max_len:
                        max_len = avg_len
                        best_col = c
            target_col = best_col

        templates = []
        skip_exact = set(
            content_keywords
            + title_keywords
            + [
                "off", "none", "順番", "ランダム",
                "検索キーワード", "検索タイプ", "リプurl", "フォローurl",
                "固定文章本文", "固定文章タイトル", "備考・メモ", "備考メモ", "備考",
            ]
        )
        for row in data_rows:
            if not row or len(row) <= target_col:
                continue
            val = row[target_col]
            if val is not None:
                s = str(val).strip()
                s_low = s.lower()
                s_clean = s_low.replace(" ", "").replace("　", "").replace("_", "")
                if s and not s.startswith("【") and not s.startswith("※") and s_low not in skip_exact and s_clean not in skip_exact:
                    templates.append(s)
        return templates

    def _read_fixed_text_sheet_from_wb(self, wb, action_type: str = "reply") -> dict:
        """開いているWorkbookから『DM / リプライ / 引用リツイート』(案2縦並び / Plan 2『*_リスト』・旧『*固定文章』『*内容』互換)を読込"""
        act_low = str(action_type or "").strip().lower()
        if "dm" in act_low:
            plan1_cands = ["DM", "dm"]
            sheet_candidates = ["DM_リスト", "DMリスト", "DM固定文章", "dm固定文章", "DM内容", "dm内容", "DM", "dm", "メッセージ内容", "DM文面"]
        elif "quote" in act_low or "引用" in act_low:
            plan1_cands = ["引用リツイート", "引用RT", "引用rt"]
            sheet_candidates = ["引用RT_リスト", "引用RTリスト", "引用リツイート_リスト", "引用リツイートリスト", "引用リツイート固定文章", "引用RT固定文章", "引用固定文章", "引用リツイート内容", "引用RT内容", "引用リツイート"]
        else:
            plan1_cands = ["リプライ", "リプ"]
            sheet_candidates = ["リプライ_リスト", "リプライリスト", "リプ_リスト", "リプリスト", "リプライ固定文章", "リプ固定文章", "リプライ内容", "リプライ文面", "リプライ"]

        res = {"fixed_text_mode": "off", "found_mode": False, "fixed_texts": [], "has_sheet": False}
        sheet = None
        for p1_name in plan1_cands:
            if p1_name in wb.sheetnames and _is_combined_action_sheet(wb[p1_name]):
                sheet = wb[p1_name]
                break
        if sheet is None:
            for sname in sheet_candidates:
                if sname in wb.sheetnames:
                    sheet = wb[sname]
                    break
        if sheet is None:
            norm_map = {
                s.replace(" ", "").replace("　", "").replace("_", "").lower(): s
                for s in wb.sheetnames
            }
            for cand in sheet_candidates:
                ck = cand.replace(" ", "").replace("　", "").replace("_", "").lower()
                if ck in norm_map:
                    sheet = wb[norm_map[ck]]
                    break
        if sheet is None:
            return res

        res["has_sheet"] = True
        try:
            all_rows = list(sheet.iter_rows(values_only=True))
        except Exception:
            all_rows = []
        is_right = _has_right_side_list(sheet)
        is_vert = (not is_right) and self._has_vertical_list_sections(all_rows)
        if is_vert:
            sec_rows = self._extract_vertical_section_rows(all_rows, ("固定文章",))
            for r in sec_rows[:10]:
                if not r:
                    continue
                k_raw = str(r[0] or "").strip()
                k_clean = k_raw.replace(" ", "").replace("　", "").replace("_", "").lower()
                if any(m in k_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
                    val = str(r[1]).strip() if len(r) > 1 and r[1] is not None else ""
                    res["fixed_text_mode"] = self._normalize_fixed_text_mode(val)
                    res["found_mode"] = True
                    break
            res["fixed_texts"] = self._extract_sheet_messages(sheet, rows_override=sec_rows)
            return res

        start_c = 12 if is_right else 0
        try:
            for r in all_rows[:12]:
                if not r:
                    continue
                found_in_row = False
                for col_i in range(start_c, max(start_c, len(r) - 1)):
                    k_raw = str(r[col_i] or "").strip()
                    if not k_raw or k_raw.startswith(("【", "※", "▼", "──")):
                        continue
                    k_clean = k_raw.replace(" ", "").replace("　", "").replace("_", "").lower()
                    if any(m in k_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
                        val = str(r[col_i + 1]).strip() if len(r) > (col_i + 1) and r[col_i + 1] is not None else ""
                        res["fixed_text_mode"] = self._normalize_fixed_text_mode(val)
                        res["found_mode"] = True
                        found_in_row = True
                        break
                if found_in_row:
                    break
        except Exception:
            pass
        res["fixed_texts"] = self._extract_sheet_messages(sheet)
        return res

    def _read_legacy_fixed_texts_from_ai_sheet(self, wb, action_type: str = "reply") -> dict:
        """旧形式（AIプロンプト_*シート内に記載された固定文章挿入/固定文章1..30）の後方互換読込"""
        act_low = str(action_type or "").strip().lower()
        if "dm" in act_low:
            dedicated_names = ["aiプロンプトdm", "aiプロンプト(dm)", "dmaiプロンプト", "dmプロンプト", "aiプロンプトダイレクトメッセージ"]
        elif "quote" in act_low or "引用" in act_low:
            dedicated_names = ["aiプロンプト引用リツイート", "aiプロンプト引用rt", "aiプロンプト引用", "aiプロンプト(引用リツイート)", "aiプロンプト(引用rt)"]
        else:
            dedicated_names = ["aiプロンプトリプライ", "aiプロンプト(リプライ)", "aiプロンプト返信", "リプライaiプロンプト"]
        legacy_names = ["aiプロンプト", "aiプロンプト設定", "プロンプトai"]

        ai_sheet = None
        legacy_sheet = None
        for sname in wb.sheetnames:
            sc = sname.replace(" ", "").replace("　", "").replace("_", "").replace("（", "(").replace("）", ")").lower()
            if sc in dedicated_names:
                ai_sheet = wb[sname]
                break
            if sc in legacy_names and legacy_sheet is None:
                legacy_sheet = wb[sname]
        if ai_sheet is None:
            ai_sheet = legacy_sheet
        res = {"fixed_text_mode": "off", "found_mode": False, "fixed_texts": []}
        if ai_sheet is None:
            return res
        try:
            for row in ai_sheet.iter_rows(values_only=True):
                if not row:
                    continue
                k_raw = str(row[0] or "").strip()
                if not k_raw or k_raw.startswith(("【", "※", "▼", "──")):
                    continue
                k_clean = k_raw.replace(" ", "").replace("　", "").replace("_", "").lower()
                val = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                if any(m in k_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
                    res["fixed_text_mode"] = self._normalize_fixed_text_mode(val)
                    res["found_mode"] = True
                elif any(m in k_clean for m in ["固定文章", "固定文", "末尾固定", "追加固定", "fixedtext"]):
                    if val and val.lower() not in ("off", "none", "false", "0", "なし", "無効", "不要", "使わない"):
                        res["fixed_texts"].append(val)
        except Exception:
            pass
        return res

    def load_fixed_text_settings(self, target_path_override: str = None, action_type: str = "reply") -> dict:
        """『DM固定文章 / リプライ固定文章 / 引用リツイート固定文章』(旧『*内容』及び旧AIプロンプト互換)から固定文章設定と一覧を取得"""
        res = {"fixed_text_mode": "off", "fixed_texts": [], "has_sheet": False}
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths or not os.path.exists(path):
                continue
            seen_paths.add(path)
            try:
                wb = self._safe_load_workbook(path, read_only=True)
                ft_res = self._read_fixed_text_sheet_from_wb(wb, action_type=action_type)
                legacy_ft = None
                if not ft_res["found_mode"] or not ft_res["fixed_texts"]:
                    legacy_ft = self._read_legacy_fixed_texts_from_ai_sheet(wb, action_type=action_type)
                wb.close()

                mode = ft_res["fixed_text_mode"] if ft_res["found_mode"] else (
                    legacy_ft["fixed_text_mode"] if legacy_ft and legacy_ft["found_mode"] else "off"
                )
                texts = ft_res["fixed_texts"] if ft_res["fixed_texts"] else (
                    legacy_ft["fixed_texts"] if legacy_ft else []
                )
                if ft_res["has_sheet"] or texts or (legacy_ft and legacy_ft["found_mode"]):
                    return {
                        "fixed_text_mode": mode,
                        "fixed_texts": texts,
                        "has_sheet": bool(ft_res["has_sheet"]),
                    }
            except Exception:
                pass
        return res

    def load_dm_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「DM固定文章」（旧「DM内容」）シートから送信テキスト一覧を読込"""
        ft = self.load_fixed_text_settings(target_path_override=target_path_override, action_type="dm")
        return list(ft.get("fixed_texts") or [])

    def load_reply_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「リプライ固定文章」（旧「リプライ内容」）シートから送信テキスト一覧を読込"""
        ft = self.load_fixed_text_settings(target_path_override=target_path_override, action_type="reply")
        return list(ft.get("fixed_texts") or [])

    def load_quote_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「引用リツイート固定文章」（旧「引用リツイート内容」）シートから送信テキスト一覧を読込"""
        ft = self.load_fixed_text_settings(target_path_override=target_path_override, action_type="quote")
        return list(ft.get("fixed_texts") or [])

    def _resolve_action_sheet_suffixes(self, action_type: str = "") -> tuple[str, list[str]]:
        act_low = str(action_type or "").strip().lower()
        if not act_low:
            return "", []
        if "dm" in act_low:
            return "DM", ["DM"]
        if "quote" in act_low or "引用" in act_low:
            return "引用RT", ["引用RT", "引用リツイート"]
        if "reply" in act_low or "リプライ" in act_low:
            return "リプライ", ["リプライ", "リプ"]
        return "", []

    def _get_plan2_list_sheet_candidates(self, action_type: str = "") -> list[tuple[str, list[str]]]:
        act_low = str(action_type or "").strip().lower()
        if not act_low:
            return [
                ("DM", ["DM", "DM_リスト", "DMリスト"]),
                ("リプライ", ["リプライ", "リプ", "リプライ_リスト", "リプライリスト", "リプ_リスト", "リプリスト"]),
                ("引用RT", ["引用リツイート", "引用RT", "引用RT_リスト", "引用RTリスト", "引用リツイート_リスト", "引用リツイートリスト"]),
            ]
        if "dm" in act_low:
            return [("DM", ["DM", "DM_リスト", "DMリスト"])]
        if "quote" in act_low or "引用" in act_low:
            return [("引用RT", ["引用リツイート", "引用RT", "引用RT_リスト", "引用RTリスト", "引用リツイート_リスト", "引用リツイートリスト"])]
        if "reply" in act_low or "リプ" in act_low:
            return [("リプライ", ["リプライ", "リプ", "リプライ_リスト", "リプライリスト", "リプ_リスト", "リプリスト"])]
        return []

    def _detect_plan2_list_sheet_columns(self, sheet) -> tuple[int, dict, list]:
        raw_rows = list(sheet.iter_rows(values_only=True))
        is_combined = _is_combined_action_sheet(sheet) or any(
            r and len(r) >= 13 and (
                str(r[0] or "").strip().startswith("【動作パラメータ")
                or any(str(c or "").strip() == "固定文章挿入" or str(c or "").strip().startswith("【") for c in r[12:19])
            )
            for r in raw_rows[:6]
        )
        min_col = 12 if is_combined else 0
        hdr_idx = None
        cols = {
            "kw": None,
            "kw_type": None,
            "reply_url": None,
            "follow_url": None,
            "fixed_body": None,
            "fixed_title": None,
            "note": None,
        }
        scan_limit = min(len(raw_rows), 15)
        for idx in range(scan_limit):
            row = raw_rows[idx]
            if not row:
                continue
            r_slice = row[min_col:] if len(row) > min_col else ()
            if not r_slice or self._is_fixed_text_meta_row(r_slice):
                continue
            cand_cols = dict(cols)
            matched_list_hdr = False
            for c_i, cell_v in enumerate(row):
                if c_i < min_col:
                    continue
                h_clean = (
                    str(cell_v or "")
                    .strip()
                    .lower()
                    .replace(" ", "")
                    .replace("　", "")
                    .replace("_", "")
                    .replace("(", "")
                    .replace(")", "")
                    .replace("（", "")
                    .replace("）", "")
                )
                if not h_clean:
                    continue
                if "検索キーワード" in h_clean or h_clean == "キーワード":
                    if cand_cols["kw"] is None:
                        cand_cols["kw"] = c_i
                    matched_list_hdr = True
                elif "検索タイプ" in h_clean or h_clean == "タイプ":
                    if cand_cols["kw_type"] is None:
                        cand_cols["kw_type"] = c_i
                    matched_list_hdr = True
                elif "リプurl" in h_clean or "リプライurl" in h_clean:
                    if cand_cols["reply_url"] is None:
                        cand_cols["reply_url"] = c_i
                    matched_list_hdr = True
                elif "フォローurl" in h_clean:
                    if cand_cols["follow_url"] is None:
                        cand_cols["follow_url"] = c_i
                    matched_list_hdr = True
                elif "固定文章" in h_clean and ("本文" in h_clean or "タイトル" not in h_clean):
                    if cand_cols["fixed_body"] is None:
                        cand_cols["fixed_body"] = c_i
                    matched_list_hdr = True
                elif "固定文章タイトル" in h_clean:
                    if cand_cols["fixed_title"] is None:
                        cand_cols["fixed_title"] = c_i
                elif "備考" in h_clean or h_clean == "メモ":
                    if cand_cols["note"] is None:
                        cand_cols["note"] = c_i
            if matched_list_hdr:
                hdr_idx = idx
                cols = cand_cols
                break
        if hdr_idx is None:
            if is_combined:
                return -1, {"kw": 12, "kw_type": 13, "reply_url": 14, "follow_url": 15, "fixed_body": 16, "fixed_title": 17, "note": 18}, raw_rows
            return -1, {"kw": 0, "kw_type": 1, "reply_url": 2, "follow_url": 3, "fixed_body": 4, "fixed_title": 5, "note": 6}, raw_rows
        return hdr_idx, cols, raw_rows

    def load_search_keywords(self, target_path_override: str = None, action_type: str = "") -> list[dict]:
        """「アカウント名.xlsx」の「DM / リプライ / 引用リツイート」(Plan 2『*_リスト』・旧『検索_*』) シートからキーワード一覧を読込"""
        keywords = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
        p2_groups = self._get_plan2_list_sheet_candidates(action_type)
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                try:
                    # 1. 新4シート構成 (DM / リプライ / 引用リツイート) / Plan 2 (DM_リスト / リプライ_リスト / 引用RT_リスト) 優先
                    matched_p2_sheets = []
                    for _, cand_names in p2_groups:
                        hit_s = next((wb[sn] for sn in cand_names if sn in wb.sheetnames and self._is_plan1_or_plan2_list_sheet(wb[sn])), None)
                        if hit_s is not None:
                            matched_p2_sheets.append(hit_s)
                    if matched_p2_sheets:
                        seen_kws = set()
                        for sheet in matched_p2_sheets:
                            raw_rows = list(sheet.iter_rows(values_only=True))
                            if (not _has_right_side_list(sheet)) and self._has_vertical_list_sections(raw_rows):
                                sec_rows = self._extract_vertical_section_rows(raw_rows, ("検索キーワード",))
                                kw_col, kt_col = 0, 1
                                start_i = 0
                                for idx_r, r_v in enumerate(sec_rows[:4]):
                                    c0 = str(r_v[0] or "").strip() if r_v else ""
                                    if "検索キーワード" in c0 or c0 == "キーワード":
                                        start_i = idx_r + 1
                                        break
                                for row in sec_rows[start_i:]:
                                    if not row or len(row) <= kw_col or not row[kw_col]:
                                        continue
                                    kw = str(row[kw_col]).strip()
                                    if not kw or kw.startswith(("【", "※")) or kw in ("検索キーワード", "キーワード"):
                                        continue
                                    search_type = str(row[kt_col]).strip() if len(row) > kt_col and row[kt_col] else "最新"
                                    if not suffixes:
                                        kp = (kw.lower(), search_type)
                                        if kp in seen_kws:
                                            continue
                                        seen_kws.add(kp)
                                    keywords.append({"keyword": kw, "search_type": search_type})
                                continue
                            hdr_idx, cols, raw_rows = self._detect_plan2_list_sheet_columns(sheet)
                            kw_col = cols["kw"] if cols["kw"] is not None else 0
                            kt_col = cols["kw_type"] if cols["kw_type"] is not None else 1
                            start_i = (hdr_idx + 1) if hdr_idx >= 0 else 4
                            for row in raw_rows[start_i:]:
                                if not row or len(row) <= kw_col or not row[kw_col]:
                                    continue
                                kw = str(row[kw_col]).strip()
                                if not kw or kw.startswith(("【", "※")) or kw in ("検索キーワード", "キーワード"):
                                    continue
                                search_type = str(row[kt_col]).strip() if len(row) > kt_col and row[kt_col] else "最新"
                                if not suffixes:
                                    kp = (kw.lower(), search_type)
                                    if kp in seen_kws:
                                        continue
                                    seen_kws.add(kp)
                                keywords.append({"keyword": kw, "search_type": search_type})
                        return keywords

                    if suffixes:
                        split_cands = []
                        for sfx in suffixes:
                            split_cands.extend([f"検索_{sfx}", f"検索キーワード_{sfx}"])
                        matched_split = next((s for s in split_cands if s in wb.sheetnames), None)
                        if matched_split:
                            sheet = wb[matched_split]
                            for row in sheet.iter_rows(min_row=2, values_only=True):
                                if row and row[0]:
                                    kw = str(row[0]).strip()
                                    search_type = str(row[1]).strip() if len(row) > 1 and row[1] else "最新"
                                    keywords.append({"keyword": kw, "search_type": search_type})
                            return keywords
                    if "検索キーワード" in wb.sheetnames:
                        sheet = wb["検索キーワード"]
                        for row in sheet.iter_rows(min_row=2, values_only=True):
                            if row and row[0]:
                                kw = str(row[0]).strip()
                                search_type = str(row[1]).strip() if len(row) > 1 and row[1] else "最新"
                                keywords.append({"keyword": kw, "search_type": search_type})
                    elif not suffixes:
                        seen_kws = set()
                        for sfx in ["DM", "リプライ", "リプ", "引用RT", "引用リツイート"]:
                            for prefix in ["検索_", "検索キーワード_"]:
                                sname = f"{prefix}{sfx}"
                                if sname in wb.sheetnames:
                                    sheet = wb[sname]
                                    for row in sheet.iter_rows(min_row=2, values_only=True):
                                        if row and row[0]:
                                            kw = str(row[0]).strip()
                                            search_type = str(row[1]).strip() if len(row) > 1 and row[1] else "最新"
                                            key_pair = (kw.lower(), search_type)
                                            if key_pair not in seen_kws:
                                                seen_kws.add(key_pair)
                                                keywords.append({"keyword": kw, "search_type": search_type})
                finally:
                    wb.close()
                if keywords:
                    break
        return keywords

    def load_reply_urls(self, target_path_override: str = None, action_type: str = "") -> list[str]:
        """「アカウント名.xlsx」の「DM / リプライ / 引用リツイート」(Plan 2『*_リスト』・旧『リプURL_*』) シートからリプライURL一覧を読込"""
        urls = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
        p2_groups = self._get_plan2_list_sheet_candidates(action_type)
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                try:
                    matched_p2_sheets = []
                    for _, cand_names in p2_groups:
                        hit_s = next((wb[sn] for sn in cand_names if sn in wb.sheetnames and self._is_plan1_or_plan2_list_sheet(wb[sn])), None)
                        if hit_s is not None:
                            matched_p2_sheets.append(hit_s)
                    if matched_p2_sheets:
                        seen_urls = set()
                        for sheet in matched_p2_sheets:
                            raw_rows = list(sheet.iter_rows(values_only=True))
                            if (not _has_right_side_list(sheet)) and self._has_vertical_list_sections(raw_rows):
                                sec_rows = self._extract_vertical_section_rows(raw_rows, ("リプurl", "リプライurl"))
                                url_col = 0
                                start_i = 0
                                for idx_r, r_v in enumerate(sec_rows[:4]):
                                    c0 = str(r_v[0] or "").strip().lower() if r_v else ""
                                    if "リプurl" in c0 or "リプライurl" in c0:
                                        start_i = idx_r + 1
                                        break
                                for row in sec_rows[start_i:]:
                                    if not row or len(row) <= url_col or not row[url_col]:
                                        continue
                                    u = str(row[url_col]).strip()
                                    if not u or u.startswith(("【", "※")) or u in ("リプURL", "リプライURL"):
                                        continue
                                    if not suffixes:
                                        if u.lower() in seen_urls:
                                            continue
                                        seen_urls.add(u.lower())
                                    urls.append(u)
                                continue
                            hdr_idx, cols, raw_rows = self._detect_plan2_list_sheet_columns(sheet)
                            url_col = cols["reply_url"] if cols["reply_url"] is not None else 2
                            start_i = (hdr_idx + 1) if hdr_idx >= 0 else 4
                            for row in raw_rows[start_i:]:
                                if not row or len(row) <= url_col or not row[url_col]:
                                    continue
                                u = str(row[url_col]).strip()
                                if not u or u.startswith(("【", "※")) or u in ("リプURL", "リプライURL"):
                                    continue
                                if not suffixes:
                                    if u.lower() in seen_urls:
                                        continue
                                    seen_urls.add(u.lower())
                                urls.append(u)
                        return urls

                    if suffixes:
                        split_cands = []
                        for sfx in suffixes:
                            split_cands.extend([f"リプURL_{sfx}", f"リプライURL_{sfx}", f"URLリスト_リプライ_{sfx}", f"リスト_リプライ_{sfx}"])
                        matched_split = next((s for s in split_cands if s in wb.sheetnames), None)
                        if matched_split:
                            sheet = wb[matched_split]
                            for row in sheet.iter_rows(min_row=2, values_only=True):
                                if row and row[0]:
                                    urls.append(str(row[0]).strip())
                            return urls
                    found_legacy = False
                    for sname in ["URLリスト_リプライ", "リスト_リプライ"]:
                        if sname in wb.sheetnames:
                            found_legacy = True
                            sheet = wb[sname]
                            for row in sheet.iter_rows(min_row=2, values_only=True):
                                if row and row[0]:
                                    urls.append(str(row[0]).strip())
                            break
                    if not found_legacy and not suffixes:
                        seen_urls = set()
                        for sfx in ["DM", "リプライ", "リプ", "引用RT", "引用リツイート"]:
                            for prefix in ["リプURL_", "リプライURL_", "URLリスト_リプライ_", "リスト_リプライ_"]:
                                sname = f"{prefix}{sfx}"
                                if sname in wb.sheetnames:
                                    sheet = wb[sname]
                                    for row in sheet.iter_rows(min_row=2, values_only=True):
                                        if row and row[0]:
                                            u = str(row[0]).strip()
                                            if u.lower() not in seen_urls:
                                                seen_urls.add(u.lower())
                                                urls.append(u)
                finally:
                    wb.close()
                if urls:
                    break
        return urls

    def load_follow_urls(self, target_path_override: str = None, action_type: str = "") -> list[str]:
        """「アカウント名.xlsx」の「DM / リプライ / 引用リツイート」(Plan 2『*_リスト』・旧『フォローURL_*』) シートからフォローURL一覧を読込"""
        urls = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
        p2_groups = self._get_plan2_list_sheet_candidates(action_type)
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                try:
                    matched_p2_sheets = []
                    for _, cand_names in p2_groups:
                        hit_s = next((wb[sn] for sn in cand_names if sn in wb.sheetnames and self._is_plan1_or_plan2_list_sheet(wb[sn])), None)
                        if hit_s is not None:
                            matched_p2_sheets.append(hit_s)
                    if matched_p2_sheets:
                        seen_urls = set()
                        for sheet in matched_p2_sheets:
                            raw_rows = list(sheet.iter_rows(values_only=True))
                            if (not _has_right_side_list(sheet)) and self._has_vertical_list_sections(raw_rows):
                                sec_rows = self._extract_vertical_section_rows(raw_rows, ("フォローurl",))
                                url_col = 0
                                start_i = 0
                                for idx_r, r_v in enumerate(sec_rows[:4]):
                                    c0 = str(r_v[0] or "").strip().lower() if r_v else ""
                                    if "フォローurl" in c0:
                                        start_i = idx_r + 1
                                        break
                                for row in sec_rows[start_i:]:
                                    if not row or len(row) <= url_col or not row[url_col]:
                                        continue
                                    u = str(row[url_col]).strip()
                                    if not u or u.startswith(("【", "※")) or u in ("フォローURL",):
                                        continue
                                    if not suffixes:
                                        if u.lower() in seen_urls:
                                            continue
                                        seen_urls.add(u.lower())
                                    urls.append(u)
                                continue
                            hdr_idx, cols, raw_rows = self._detect_plan2_list_sheet_columns(sheet)
                            url_col = cols["follow_url"] if cols["follow_url"] is not None else 3
                            start_i = (hdr_idx + 1) if hdr_idx >= 0 else 4
                            for row in raw_rows[start_i:]:
                                if not row or len(row) <= url_col or not row[url_col]:
                                    continue
                                u = str(row[url_col]).strip()
                                if not u or u.startswith(("【", "※")) or u in ("フォローURL",):
                                    continue
                                if not suffixes:
                                    if u.lower() in seen_urls:
                                        continue
                                    seen_urls.add(u.lower())
                                urls.append(u)
                        return urls

                    if suffixes:
                        split_cands = []
                        for sfx in suffixes:
                            split_cands.extend([f"フォローURL_{sfx}", f"URLリスト_フォロー_{sfx}"])
                        matched_split = next((s for s in split_cands if s in wb.sheetnames), None)
                        if matched_split:
                            sheet = wb[matched_split]
                            for row in sheet.iter_rows(min_row=2, values_only=True):
                                if row and row[0]:
                                    urls.append(str(row[0]).strip())
                            return urls
                    if "URLリスト_フォロー" in wb.sheetnames:
                        sheet = wb["URLリスト_フォロー"]
                        for row in sheet.iter_rows(min_row=2, values_only=True):
                            if row and row[0]:
                                urls.append(str(row[0]).strip())
                    elif not suffixes:
                        seen_urls = set()
                        for sfx in ["DM", "リプライ", "リプ", "引用RT", "引用リツイート"]:
                            for prefix in ["フォローURL_", "URLリスト_フォロー_"]:
                                sname = f"{prefix}{sfx}"
                                if sname in wb.sheetnames:
                                    sheet = wb[sname]
                                    for row in sheet.iter_rows(min_row=2, values_only=True):
                                        if row and row[0]:
                                            u = str(row[0]).strip()
                                            if u.lower() not in seen_urls:
                                                seen_urls.add(u.lower())
                                                urls.append(u)
                finally:
                    wb.close()
                if urls:
                    break
        return urls

    def load_ai_prompt_config(self, target_path_override: str = None, legacy_extra_prompt: str = "", action_type: str = "reply") -> dict:
        """
        アカウント名.xlsx (例: wqwq1320.xlsx) の「AIプロンプト_DM」「AIプロンプト_リプライ」「AIプロンプト_引用リツイート」（または旧「AIプロンプト」）シートから
        1.導入文 / 2.あなたの役割 / 3.キャラ設定・発信スタンス / 4.目的 / 5.ターゲット選定基準 / 6.アカウント知識DB・DB、情報の取り扱いルール /
        7.口調・文体ルール / 8.対象の投稿情報 / 9.対象者・引用元の分析 / 10.作成方針・自動選定 / 11.CTA（行動喚起） / 12.NGルール / 13.出力ルール を読込。
        空欄または「OFF」「なし」「無効」で各項目を無効化可能。旧構成・固定表記も自動互換対応。
        """
        act_low = str(action_type or "").lower()
        is_dm = "dm" in act_low
        is_quote = (not is_dm) and ("quote" in act_low)
        if is_dm:
            default_cfg = {
                "free_prompt": "",
                "intro": "以下の対象者・投稿情報に対して、魅力的な{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上の投稿やプロフィール文脈を理解したうえで、相手に寄り添った自然なダイレクトメッセージ（DM）を作成する担当者です。",
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、警戒心を与えない丁寧な会話を心がけてください。"
                ),
                "purpose": (
                    "・投稿内容やプロフィールを踏まえて個別に寄り添い、「丁寧に見てくれている誠実な担当者」という安心感を持ってもらうこと\n"
                    "・いきなり条件を押し付けず、仕事探しや相談が必要なときに気軽に返信してもらえる関係を作ること"
                ),
                "target_criteria": (
                    "・大阪や関西エリアの夜職・出稼ぎ・転職・働き方に関心がありそうな投稿者やプロフィールを持つ対象者を優先する\n"
                    "・明らかに同業他店舗のスカウト・紹介業者アカウントは対象外とする"
                ),
                "knowledge_db": (
                    "※投稿内容や対象者の状況と関係がある情報だけを自然に会話へ取り入れてください（無関係な情報は入れないこと）。\n"
                    "・エリア：大阪・信太山新地（JR阪和線「信太山駅」周辺エリア）\n"
                    "・募集形態：店舗直接採用（紹介業者・仲介を通さない直接募集）\n"
                    "・働き方：短期・出稼ぎ・レギュラー・週1〜・時間帯など相談可能（※詳細は店舗規定に準ずる）\n"
                    "・時期・稼働傾向：連休前後や5〜6月など時期・時間帯・店舗ごとに稼働の波に差が出ることがある\n"
                    "・店舗対応：事前質問のみ・見学や条件確認だけでも歓迎／強引な引き止めなし\n"
                    "・案内窓口：募集内容や条件の詳細はプロフィール確認、またはDMにて直接質問可能"
                ),
                "tone_style": (
                    "・優しく礼儀正しい自然な日本語（挨拶〜本題〜締めまで丁寧で威圧感のない文面）\n"
                    "・相手の投稿や状況に触れてパーソナライズする\n"
                    "・スマホのDM画面で読みやすい長さ（2〜4文程度・適度な改行）\n"
                    "・絵文字は必要な場合のみ0〜2個"
                ),
                "post_format": (
                    "・Xアカウント名: {Xアカウント名}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・プロフィール文章: {プロフィール文章}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\"\n"
                    "・過去の投稿:\n"
                    "{過去の投稿}"
                ),
                "no_send_condition": (
                    "・明らかな同業他店舗のスカウト、斡旋業者、スパムBotと判断できる相手には送信しない\n"
                    "・応募や相談の余地がまったく見られない攻撃的アカウントや宣伝専用アカウントには送信しない"
                ),
                "instruction": (
                    "対象者の投稿内容・プロフィール・文脈・感情を分析したうえで、初対面のDMとして自然で返信しやすい個別メッセージを1つ作成してください。\n"
                    "・冒頭では相手の投稿内容や雰囲気に一言自然に寄り添い、テンプレート感や一斉送信感をなくしてください。\n"
                    "・当店の求人に関連する悩みや関心がある場合は、CTAに沿って店舗直接募集の特徴や質問しやすい窓口をさりげなく伝えてください。\n"
                    "・求人に関係のない内容であれば、無理に募集の話を入れず挨拶と共感中心の温かいメッセージにしてください。\n"
                    "・仲介・紹介業者のような表現は使用せず、実際の店舗採用担当者として対応してください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・キャラ・知識DB（相手と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感中心・丁寧な補足・質問しやすい案内など）検討し、"
                    "対象者に最も自然で警戒されにくい1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
                ),
                "cta": (
                    "・相手の状況や投稿内容に求人・働き方への関心が見られる場合は、「もし気になる点や条件面で知りたいことがあれば、いつでもこのままご返信ください」と柔らかい返答のきっかけを添えてください。\n"
                    "・求人に関係のない日常投稿や初対面の相手には無理に勧誘・CTAを入れず、まずは挨拶と自然な共感で信頼感を優先してください。"
                ),
                "ng_rules": (
                    "・仲介業者・紹介業者・斡旋業者のような第三者表現（「ご紹介します」「案内できますよ」等）は禁止\n"
                    "・強い営業感・スカウトテンプレ感・長文の募集要項貼り付けは禁止\n"
                    "・実態と異なる誇大な保証や断定表現（「絶対に稼げる」等）は禁止\n"
                    "・相手と無関係な募集リンクやハッシュタグ（#）の羅列は禁止\n"
                    "・毎回同じ書き出しや機械的な挨拶を繰り返さない"
                ),
                "output_rule": (
                    "・実際にXのDMで送信する本文のみを1つ出力してください（250文字以内目安）\n"
                    "・「【DM案】」「件名:」「はい、作成しました」などの見出し・前置き・引用符（「」\"\"）・補足説明は一切出力しないでください"
                ),
                "field_order": list(_DEFAULT_PROMPT_FIELD_ORDER),
                "fixed_text_mode": "off",
                "fixed_texts": [],
                "has_sheet": False,
            }
        elif is_quote:
            default_cfg = {
                "free_prompt": "",
                "intro": "以下の投稿を引用し、フォロワーや閲覧者にとって価値のある{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上で他者の投稿を引用し、自身のフォロワーや仕事探し中の閲覧者に向けて有益な視点・感想・補足を届ける発信担当者です。",
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、安心感のある発信を心がけてください。"
                ),
                "purpose": (
                    "・引用元の話題や現場の声に対して実体験や店舗目線の補足を添え、「現場を分かっている誠実な店舗」という信頼感を持ってもらうこと\n"
                    "・タイムライン経由で投稿を見た求職者やフォロワーが、安心してプロフィール確認やDM相談へ進めるきっかけを作ること"
                ),
                "target_criteria": (
                    "・仕事探し・働き方・現場の本音・生活や収入に関する共感性の高いポストを対象とする\n"
                    "・攻撃的・炎上目的・宣伝Botのみの投稿は対象外とする"
                ),
                "knowledge_db": (
                    "※投稿内容と関係がある情報だけを自然に会話へ取り入れてください（無関係な情報は入れないこと）。\n"
                    "・エリア：大阪・信太山新地（JR阪和線「信太山駅」周辺エリア）\n"
                    "・募集形態：店舗直接採用（紹介業者・仲介を通さない直接募集）\n"
                    "・働き方：短期・出稼ぎ・レギュラー・週1〜・時間帯など相談可能（※詳細は店舗規定に準ずる）\n"
                    "・時期・稼働傾向：連休前後や5〜6月など時期・時間帯・店舗ごとに稼働の波に差が出ることがある\n"
                    "・店舗対応：事前質問のみ・見学や条件確認だけでも歓迎／強引な引き止めなし\n"
                    "・案内窓口：募集内容や条件の詳細はプロフィール確認、またはDMにて直接質問可能"
                ),
                "tone_style": (
                    "・優しく自然な日本語\n"
                    "・丁寧語を基本に、タイムラインで読みやすい親しみのある表現\n"
                    "・短く要点が伝わる文章（1〜3文程度）\n"
                    "・引用元の内容を踏まえて独自の視点や共感を添える\n"
                    "・絵文字は必要な場合のみ0〜2個"
                ),
                "post_format": (
                    "・Xアカウント名: {Xアカウント名}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・プロフィール文章: {プロフィール文章}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\"\n"
                    "・過去の投稿:\n"
                    "{過去の投稿}"
                ),
                "no_send_condition": (
                    "・攻撃的・炎上目的・政治/宗教論争・スパムBot投稿には引用投稿しない\n"
                    "・店舗や閲覧者の印象を損ねるネガティブな話題には無理に反応しない"
                ),
                "instruction": (
                    "引用元の投稿内容・主張・背景を分析したうえで、自分のフォロワーや閲覧者にも価値が伝わる引用リツイートコメントを1つ作成してください。\n"
                    "・元投稿を単に言い換えるだけでなく、店舗側の視点・共感・補足・現場感のいずれかを1つ添えてください。\n"
                    "・求人・働き方に関連する話題であれば、CTAに沿って店舗直接募集の特徴や相談窓口を自然に伝えてください。\n"
                    "・求人に関係のない話題では無理に宣伝を絡めず、元投稿への敬意ある感想・共感のみにしてください。\n"
                    "・元投稿者への直接の挨拶（「リプ失礼します」等）ではなく、タイムライン向けの引用コメントとして書いてください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・キャラ・知識DB（投稿と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感・補足・店舗視点の共有など）検討し、"
                    "引用元の投稿に最も自然で価値のある1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
                ),
                "cta": (
                    "・引用元の話題が働き方や条件・業界事情に関わる場合は、タイムラインの閲覧者に向けて「気になる点や条件の詳細はプロフィールやDMから気軽にどうぞ」と自然に案内してください。\n"
                    "・雑談や一般的な共感ネタの場合は無理に募集案内を入れず、フォローやプロフィール閲覧につながる共感・気づきを残してください。"
                ),
                "ng_rules": (
                    "・仲介業者・紹介業者・斡旋業者のような第三者表現（「ご紹介します」「案内できますよ」等）は禁止\n"
                    "・強い営業感・露骨なスカウト・勧誘文の押し付けは禁止\n"
                    "・元投稿への批判・否定・上から目線の解説は禁止\n"
                    "・実態と異なる誇大な保証や断定表現（「絶対に稼げる」等）は禁止\n"
                    "・求人に関係のない投稿へ無理に求人の話をねじ込まない\n"
                    "・ハッシュタグ（#）は使わない"
                ),
                "output_rule": (
                    "・実際にXへ投稿する引用リツイート本文のみを1つ出力してください（140文字以内）\n"
                    "・「【引用案】」「はい、作成しました」などの見出し・前置き・引用符（「」\"\"）・補足説明は一切出力しないでください"
                ),
                "field_order": list(_DEFAULT_PROMPT_FIELD_ORDER),
                "fixed_text_mode": "off",
                "fixed_texts": [],
                "has_sheet": False,
            }
        else:
            default_cfg = {
                "free_prompt": "",
                "intro": "以下の投稿に対して、魅力的な{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上の投稿内容を理解したうえで、相手に寄り添った自然なコミュニケーションを行う担当者です。",
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、安心感のある会話を心がけてください。"
                ),
                "purpose": (
                    "・投稿者の気持ちや現場感に共感し、「誠実で話しかけやすい採用担当者」という安心感を持ってもらうこと\n"
                    "・強い営業や勧誘をせず、仕事探しや相談が必要なときにプロフィールやDMで気軽に声をかけてもらえる関係を作ること"
                ),
                "target_criteria": (
                    "・悩み・相談・仕事探し・日々の実感を呟いている一般投稿者を優先し、自然に会話できる相手を選ぶ\n"
                    "・スカウト・業者アカウントや自動Bot投稿は返信対象から除外する"
                ),
                "knowledge_db": (
                    "※投稿内容と関係がある情報だけを自然に会話へ取り入れてください（無関係な情報は入れないこと）。\n"
                    "・エリア：大阪・信太山新地（JR阪和線「信太山駅」周辺エリア）\n"
                    "・募集形態：店舗直接採用（紹介業者・仲介を通さない直接募集）\n"
                    "・働き方：短期・出稼ぎ・レギュラー・週1〜・時間帯など相談可能（※詳細は店舗規定に準ずる）\n"
                    "・時期・稼働傾向：連休前後や5〜6月など時期・時間帯・店舗ごとに稼働の波に差が出ることがある\n"
                    "・店舗対応：事前質問のみ・見学や条件確認だけでも歓迎／強引な引き止めなし\n"
                    "・案内窓口：募集内容や条件の詳細はプロフィール確認、またはDMにて直接質問可能"
                ),
                "tone_style": (
                    "・優しく自然な日本語\n"
                    "・丁寧語を基本に、親しみを感じる柔らかい表現\n"
                    "・短く読みやすい文章（1〜2文程度）\n"
                    "・相手の投稿内容を理解してから返信する\n"
                    "・絵文字は必要な場合のみ0〜2個"
                ),
                "post_format": (
                    "・Xアカウント名: {Xアカウント名}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・プロフィール文章: {プロフィール文章}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\"\n"
                    "・過去の投稿:\n"
                    "{過去の投稿}"
                ),
                "no_send_condition": (
                    "・同業スカウト・斡旋業者・自動Bot・攻撃的な愚痴には返信しない\n"
                    "・会話が不自然になる話題（訃報・深刻なトラブル・宣伝のみの投稿）には返信しない"
                ),
                "instruction": (
                    "リプライ元の投稿内容・文脈・感情を分析したうえで、話題に自然に噛み合う返信を1つ作成してください。\n"
                    "・当店の求人に関連する話題であれば、店舗で直接募集していることや、時期・仕事内容・待遇について質問できることを自然に伝えてください。\n"
                    "・求人に関係のない投稿には無理に求人の話をしないでください。\n"
                    "・相手が仕事探しに興味を持っている場合は、CTAに沿ってプロフィール確認やDM相談をさりげなく案内してください。\n"
                    "・仲介・紹介業者のような表現は使用せず、実際の店舗採用担当者として対応してください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・キャラ・知識DB（投稿と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、"
                    "対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
                ),
                "cta": (
                    "・投稿内容に共感しつつ、仕事探しや環境選びに関心がありそうな場合は、プロフィール記載の募集情報を見てもらうか、気になる点があればDMで気軽に質問してもらえる流れを作ってください。\n"
                    "・求人に関係のない日常投稿では無理にCTAを入れず、まずは会話の親近感と信頼感を優先してください。"
                ),
                "ng_rules": (
                    "・仲介業者・紹介業者・斡旋業者のような第三者表現（「ご紹介します」「案内できますよ」等）は禁止\n"
                    "・強い営業感・露骨なスカウト・勧誘文の押し付けは禁止\n"
                    "・実態と異なる誇大な保証や断定表現（「絶対に稼げる」等）は禁止\n"
                    "・求人に関係のない投稿へ無理に求人の話をねじ込まない\n"
                    "・毎回同じ書き出しや定型フレーズを繰り返さない・ハッシュタグ（#）は使わない"
                ),
                "output_rule": (
                    "・実際にXへ投稿するリプライ本文のみを1つ出力してください（140文字以内）\n"
                    "・「【返信案】」「はい、作成しました」などの見出し・前置き・引用符（「」\"\"）・補足説明は一切出力しないでください"
                ),
                "field_order": list(_DEFAULT_PROMPT_FIELD_ORDER),
                "fixed_text_mode": "off",
                "fixed_texts": [],
                "has_sheet": False,
            }

        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()

        def _norm_prompt_cell(v: str) -> str:
            s = (v or "").strip()
            if s.lower() in ("off", "none", "false", "0", "なし", "無効", "不要", "使わない"):
                return ""
            return s

        if is_dm:
            dedicated_names = [
                "aiプロンプトdm", "aiプロンプト(dm)", "dmaiプロンプト", "dmプロンプト",
                "aiプロンプトダイレクトメッセージ", "aiプロンプト(ダイレクトメッセージ)", "aiプロンプトメッセージ",
            ]
            plan1_names = ["dm"]
            plan2_names = ["dm設定"]
        elif is_quote:
            dedicated_names = [
                "aiプロンプト引用リツイート", "aiプロンプト引用rt", "aiプロンプト引用",
                "aiプロンプト(引用リツイート)", "aiプロンプト(引用rt)", "aiプロンプト(引用)",
                "引用リツイートaiプロンプト", "引用rtプロンプト", "引用プロンプト",
            ]
            plan1_names = ["引用リツイート", "引用rt"]
            plan2_names = ["引用rt設定", "引用リツイート設定"]
        else:
            dedicated_names = [
                "aiプロンプトリプライ", "aiプロンプト(リプライ)", "aiプロンプト返信",
                "aiプロンプト(返信)", "リプライaiプロンプト", "リプライプロンプト",
            ]
            plan1_names = ["リプライ", "リプ"]
            plan2_names = ["リプライ設定", "リプ設定"]
        legacy_names = ["aiプロンプト", "aiプロンプト設定", "プロンプトai"]

        for path in paths:
            if path in seen_paths or not os.path.exists(path):
                continue
            seen_paths.add(path)
            try:
                wb = self._safe_load_workbook(path, read_only=True)
                ai_sheet = None
                plan1_sheet = None
                plan2_sheet = None
                legacy_sheet = None
                detail_rows_override = None

                for sname in wb.sheetnames:
                    sc = (
                        sname.replace(" ", "")
                        .replace("　", "")
                        .replace("_", "")
                        .replace("（", "(")
                        .replace("）", ")")
                        .lower()
                    )
                    if sc in dedicated_names and ai_sheet is None:
                        ai_sheet = wb[sname]
                    if sc in plan1_names and plan1_sheet is None and _is_combined_action_sheet(wb[sname]):
                        plan1_sheet = wb[sname]
                    if sc in plan2_names and plan2_sheet is None:
                        plan2_sheet = wb[sname]
                    if sc in legacy_names and legacy_sheet is None:
                        legacy_sheet = wb[sname]

                plan1_has_inline_ai = False
                if plan1_sheet is not None:
                    try:
                        for pr in plan1_sheet.iter_rows(values_only=True):
                            if pr and str(pr[0] or "").strip().startswith("【") and "aiプロンプト" in str(pr[0] or "").lower():
                                plan1_has_inline_ai = True
                                break
                    except Exception:
                        pass

                is_combined_settings_sheet = False
                if ai_sheet is not None:
                    is_combined_settings_sheet = False
                elif plan1_has_inline_ai and plan1_sheet is not None:
                    ai_sheet = plan1_sheet
                    is_combined_settings_sheet = True
                else:
                    ai_detail_ws = self._find_ai_detail_sheet_from_wb(wb)
                    if ai_detail_ws is not None:
                        d_k = "dm" if is_dm else ("quote" if is_quote else "reply")
                        detail_rows_override = self._extract_domain_rows_from_multi_sheet(
                            list(ai_detail_ws.iter_rows(values_only=True)), d_k
                        )
                        if detail_rows_override:
                            ai_sheet = ai_detail_ws
                            is_combined_settings_sheet = True
                    if ai_sheet is None and plan1_sheet is not None:
                        ai_sheet = plan1_sheet
                        is_combined_settings_sheet = True
                    elif ai_sheet is None and plan2_sheet is not None:
                        ai_sheet = plan2_sheet
                        is_combined_settings_sheet = True
                    elif ai_sheet is None:
                        ai_sheet = legacy_sheet

                if ai_sheet is not None:
                    res = {
                        "free_prompt": "",
                        "intro": "__AUTO__",
                        "role": "",
                        "character": "",
                        "purpose": "",
                        "target_criteria": "",
                        "knowledge_db": "",
                        "tone_style": "",
                        "post_format": "__AUTO__",
                        "no_send_condition": "",
                        "instruction": "",
                        "examples": "",
                        "selection_rule": "__AUTO__",
                        "cta": "",
                        "ng_rules": "",
                        "output_rule": "",
                        "field_order": [],
                        "fixed_text_mode": "off",
                        "fixed_texts": [],
                        "has_sheet": True,
                    }

                    def _norm_fixed_mode(v: str) -> str:
                        return self._normalize_fixed_text_mode(v)

                    def _rec_ord(key_name: str):
                        if key_name in _DEFAULT_PROMPT_FIELD_ORDER and key_name not in res["field_order"]:
                            res["field_order"].append(key_name)

                    saw_post_row = False
                    saw_fixed_mode_in_ai = False
                    post_format_parts = []
                    rows = list(detail_rows_override) if detail_rows_override else list(ai_sheet.iter_rows(values_only=True))
                    in_prompt_block = not is_combined_settings_sheet
                    for row in rows:
                        if not row:
                            continue
                        k_raw = str(row[0] or "").strip()
                        if is_combined_settings_sheet:
                            if k_raw.startswith("【"):
                                if "aiプロンプト" in k_raw.lower():
                                    in_prompt_block = True
                                    continue
                                elif in_prompt_block:
                                    break
                                else:
                                    continue
                            if k_raw.startswith("▼") and in_prompt_block:
                                break
                            if not in_prompt_block:
                                continue
                        if not k_raw or k_raw.startswith(("【", "※", "▼", "──")):
                            continue
                        k_clean = k_raw.replace(" ", "").replace("　", "").replace("_", "").lower()
                        if k_clean in ["項目", "設定項目", "プロンプト項目", "キー", "key", "item"]:
                            continue
                        val = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                        is_legacy_auto = val.startswith(("（実行時に自動挿入", "(実行時に自動挿入"))
                        if any(m in k_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
                            res["fixed_text_mode"] = _norm_fixed_mode(val)
                            saw_fixed_mode_in_ai = True
                        elif any(m in k_clean for m in ["固定文章", "固定文", "末尾固定", "追加固定", "fixedtext"]):
                            norm_ft = _norm_prompt_cell(val)
                            if norm_ft:
                                res["fixed_texts"].append(norm_ft)
                        elif k_clean in ("プロンプト", "自由プロンプト", "フリープロンプト", "freeprompt"):
                            res["free_prompt"] = _norm_prompt_cell(val)
                            _rec_ord("free_prompt")
                        elif any(m in k_clean for m in ["導入文", "冒頭文", "基本依頼文", "依頼文", "導入", "intro"]):
                            res["intro"] = _norm_prompt_cell(val)
                            _rec_ord("intro")
                        elif any(m in k_clean for m in ["あなたの役割", "役割", "タスク宣言", "role"]):
                            res["role"] = _norm_prompt_cell(val)
                            _rec_ord("role")
                        elif any(m in k_clean for m in ["ターゲット・送信対象の選定基準", "ターゲット・返信対象の選定基準", "ターゲット・引用対象の選定基準", "選定基準", "targetcriteria"]):
                            res["target_criteria"] = _norm_prompt_cell(val)
                            _rec_ord("target_criteria")
                        elif any(m in k_clean for m in ["具体的なcta", "cta", "行動喚起"]):
                            res["cta"] = _norm_prompt_cell(val)
                            _rec_ord("cta")
                        elif any(m in k_clean for m in ["dmの目的", "ダイレクトメッセージの目的", "メッセージの目的", "引用リツイートの目的", "引用の目的", "リプライの目的", "返信の目的", "投稿の目的", "目的", "ゴール", "purpose", "goal"]):
                            res["purpose"] = _norm_prompt_cell(val)
                            _rec_ord("purpose")
                        elif any(m in k_clean for m in ["アカウント知識", "知識db", "知識ベース", "知識データ", "店舗の前提知識", "前提知識", "参照情報", "背景知識", "ナレッジ", "店舗情報", "knowledgedb", "knowledge"]):
                            res["knowledge_db"] = _norm_prompt_cell(val)
                            _rec_ord("knowledge_db")
                        elif any(m in k_clean for m in ["キャラ", "発信スタンス", "立場", "前提", "冒頭", "persona", "character"]):
                            res["character"] = _norm_prompt_cell(val)
                            _rec_ord("character")
                        elif any(m in k_clean for m in ["口調", "文体", "トーン", "語り口", "一人称", "絵文字", "tonestyle", "tone"]):
                            res["tone_style"] = _norm_prompt_cell(val)
                            _rec_ord("tone_style")
                        elif any(m in k_clean for m in ["作成方針", "自動選定", "選定方針", "selectionrule"]):
                            res["selection_rule"] = "__AUTO__" if is_legacy_auto else _norm_prompt_cell(val)
                            _rec_ord("selection_rule")
                        elif any(m in k_clean for m in ["お手本", "サンプル", "返信例", "例文", "fewshot", "example", "sample"]):
                            res["examples"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["送信しない条件", "送信判定", "nosendcondition"]) and "ng" not in k_clean:
                            res["no_send_condition"] = _norm_prompt_cell(val)
                            _rec_ord("no_send_condition")
                        elif any(m in k_clean for m in ["ngルール", "ng表現", "禁止ワード", "禁止表現", "避ける", "送信しない条件", "ngrule", "ng"]):
                            res["ng_rules"] = _norm_prompt_cell(val)
                            _rec_ord("ng_rules")
                        elif any(m in k_clean for m in ["取得url", "対象の投稿情報", "投稿情報", "ポスト情報", "ツイート情報", "投稿フォーマット", "urlフォーマット", "postformat"]):
                            saw_post_row = True
                            _rec_ord("post_format")
                            if is_legacy_auto:
                                post_format_parts.append("__AUTO__")
                            else:
                                norm_pf = _norm_prompt_cell(val)
                                if norm_pf:
                                    post_format_parts.append(norm_pf)
                        elif any(m in k_clean for m in ["出力ルール", "出力形式", "禁止", "末尾", "outputrule", "output"]):
                            res["output_rule"] = _norm_prompt_cell(val)
                            _rec_ord("output_rule")
                        elif any(m in k_clean for m in ["対象者の状況", "心理分析", "対象者の投稿内容", "意図の分析", "引用元の分析", "意図の把握", "dm元の分析", "dm作成指示", "リプライ元の分析", "分析・文章作成指示", "分析指示", "文章作成指示", "プロンプト", "指示", "instruction", "prompt"]):
                            res["instruction"] = _norm_prompt_cell(val)
                            _rec_ord("instruction")
                    for def_k in _DEFAULT_PROMPT_FIELD_ORDER:
                        if def_k not in res["field_order"]:
                            res["field_order"].append(def_k)
                    if saw_post_row:
                        non_auto_parts = [p for p in post_format_parts if p != "__AUTO__"]
                        if non_auto_parts:
                            res["post_format"] = "\n---\n".join(non_auto_parts)
                        elif "__AUTO__" in post_format_parts:
                            res["post_format"] = "__AUTO__"
                        else:
                            res["post_format"] = ""
                    # 新仕様（DM固定文章 / リプライ固定文章 / 引用リツイート固定文章 シート側）の固定文章設定・本文を優先反映
                    ft_sheet_cfg = self._read_fixed_text_sheet_from_wb(wb, action_type=action_type)
                    if ft_sheet_cfg.get("found_mode") or not saw_fixed_mode_in_ai:
                        res["fixed_text_mode"] = ft_sheet_cfg.get("fixed_text_mode", res["fixed_text_mode"])
                    if ft_sheet_cfg.get("fixed_texts"):
                        res["fixed_texts"] = list(ft_sheet_cfg["fixed_texts"])
                    wb.close()
                    return res

                # 旧シート（プロンプト設定）互換フォールバック
                if "プロンプト設定" in wb.sheetnames:
                    sheet = wb["プロンプト設定"]
                    legacy_instr = ""
                    for row in sheet.iter_rows(min_row=2, values_only=True):
                        if row and row[0]:
                            legacy_instr = str(row[0]).strip()
                            break
                    wb.close()
                    res = dict(default_cfg)
                    extra = (legacy_extra_prompt or "").strip()
                    if extra and legacy_instr:
                        res["instruction"] = f"{legacy_instr}\n{extra}"
                    elif extra:
                        res["instruction"] = extra
                    elif legacy_instr:
                        res["instruction"] = legacy_instr
                    return res
                wb.close()
            except Exception:
                pass

        res = dict(default_cfg)
        if legacy_extra_prompt and str(legacy_extra_prompt).strip():
            res["instruction"] = str(legacy_extra_prompt).strip()
        return res

    def load_prompt_settings(self, target_path_override: str = None, action_type: str = "reply") -> str:
        """「アカウント名.xlsx」の「AIプロンプト_DM / AIプロンプト_リプライ / AIプロンプト_引用リツイート」シートから指示プロンプトを読込"""
        cfg = self.load_ai_prompt_config(target_path_override=target_path_override, action_type=action_type)
        if cfg.get("has_sheet"):
            return str(cfg.get("instruction") or "").strip()
        return str(cfg.get("instruction") or "").strip() or "取得する文章はXのポストです。相手に寄り添って文章を生成して 140文字以内で"

    def _get_target_sheet(self, wb):
        """ターゲット蓄積シート（ターゲット履歴／ターゲット一覧／ターゲット等）を判定（存在しない場合はNone）"""
        for sname in ["ターゲット履歴", "ターゲット一覧", "ターゲット", "リスト", "ターゲットリスト"]:
            if sname in wb.sheetnames:
                return wb[sname]
        for name in wb.sheetnames:
            sheet = wb[name]
            try:
                first_row = [str(cell.value or "") for cell in sheet[1]]
                if any("アカウント名" in h or "ユーザー名" in h or "ターゲットURL" in h or "screen_name" in h for h in first_row):
                    return sheet
            except Exception:
                continue
        return None

    def append_discovered_target(self, screen_name: str, source_url: str = "", target_path_override: str = None, tweet_url: str = "", display_name: str = ""):
        """旧「ターゲット履歴」シートが存在するExcelのみ追記（シート削除済みならDB管理のみとしExcelへ新規作成しない）"""
        clean_name = normalize_screen_name(screen_name)
        if not clean_name:
            return

        target_file = target_path_override or self.target_list_path
        if not os.path.exists(target_file):
            return

        for attempt in range(5):
            try:
                wb = openpyxl.load_workbook(target_file)
                sheet = None
                for sname in ["ターゲット履歴", "ターゲット一覧", "ターゲットリスト"]:
                    if sname in wb.sheetnames:
                        sheet = wb[sname]
                        break
                if sheet is None:
                    wb.close()
                    return

                # アカウント名列の特定
                name_col = 1
                for c_idx, cell in enumerate(sheet[1], start=1):
                    val = str(cell.value or "")
                    if "アカウント名" in val or "ユーザー名" in val or "screen_name" in val:
                        name_col = c_idx
                        break

                # 既存存在チェック
                exists = False
                for row_idx in range(2, sheet.max_row + 1):
                    val = normalize_screen_name(str(sheet.cell(row=row_idx, column=name_col).value or "")).lower()
                    if val == clean_name.lower():
                        exists = True
                        break

                if not exists:
                    dest_url = tweet_url if tweet_url else f"https://x.com/{clean_name}"
                    source_label = f"自動抽出: {source_url}" + (f" (表示名: {display_name})" if display_name else "")
                    new_row = [f"@{clean_name}", dest_url, "", "未送信", "", source_label]
                    last_data_row = 1
                    scan_cols = max(6, min(sheet.max_column, 10))
                    for r_chk in range(2, sheet.max_row + 1):
                        if any(sheet.cell(row=r_chk, column=c_chk).value not in (None, "") for c_chk in range(1, scan_cols + 1)):
                            last_data_row = r_chk
                    write_row = last_data_row + 1
                    for c_i, val_i in enumerate(new_row, start=1):
                        sheet.cell(row=write_row, column=c_i, value=val_i)
                    normalize_workbook_styles(wb, repair_buffer_rows=True)
                    wb.save(target_file)

                wb.close()
                return
            except PermissionError:
                time.sleep(1.0)
            except Exception as e:
                print(f"⚠️ 新規ターゲット追記エラー: {e}")
                break

    def append_filtered_target(
        self,
        screen_name: str,
        target_url: str = "",
        source_label: str = "",
        reason: str = "",
        profile_info: str = "",
        target_path_override: str = None,
        display_name: str = "",
    ) -> tuple[bool, str]:
        """
        ターゲット選別(抽出のみ等)で合格したターゲットを「ターゲット履歴」シートに追記保存する。
        シートが未作成の場合は見やすい見出し付きで自動作成し、既存行との重複は安全にスキップする。
        戻り値: (新規追記したか, 状態メッセージ)
        """
        clean_name = normalize_screen_name(screen_name)
        if not clean_name:
            return False, "INVALID_NAME"

        target_file = target_path_override or self.target_list_path
        if not target_file or not os.path.exists(target_file):
            return False, "FILE_NOT_FOUND"

        for _attempt in range(5):
            try:
                from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

                wb = openpyxl.load_workbook(target_file)
                sheet = self._get_target_sheet(wb)
                if sheet is None:
                    sheet = wb.create_sheet(title="ターゲット履歴")
                    headers = ["アカウント名", "ターゲットURL", "個別メッセージ", "ステータス", "判定メモ", "抽出元"]
                    thin = Side(style="thin", color="94A3B8")
                    hdr_border = Border(top=thin, left=thin, bottom=thin, right=thin)
                    sheet.row_dimensions[1].height = 26
                    col_widths = [22, 42, 34, 14, 42, 36]
                    for c_idx, (h_txt, w_val) in enumerate(zip(headers, col_widths), start=1):
                        col_letter = openpyxl.utils.get_column_letter(c_idx)
                        sheet.column_dimensions[col_letter].width = w_val
                        cell = sheet.cell(row=1, column=c_idx, value=h_txt)
                        cell.fill = PatternFill(start_color="0F766E", end_color="0F766E", fill_type="solid")
                        cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                        cell.border = hdr_border

                name_col = 1
                url_col = 2
                for c_idx, cell in enumerate(sheet[1], start=1):
                    val = str(cell.value or "").strip().lower()
                    if any(k in val for k in ("アカウント名", "ユーザー名", "screen_name")):
                        name_col = c_idx
                    elif "url" in val:
                        url_col = c_idx

                dest_url = str(target_url or "").strip() or f"https://x.com/{clean_name}"
                exists = False
                for row_idx in range(2, sheet.max_row + 1):
                    r_u = normalize_screen_name(str(sheet.cell(row=row_idx, column=name_col).value or "")).lower()
                    r_url = str(sheet.cell(row=row_idx, column=url_col).value or "").strip().lower()
                    if r_u == clean_name.lower() or (dest_url and "/status/" in dest_url and r_url == dest_url.lower()):
                        exists = True
                        break

                if exists:
                    wb.close()
                    return False, "ALREADY_IN_SHEET"

                memo_parts = []
                if display_name:
                    memo_parts.append(f"名前:{display_name}")
                if reason:
                    memo_parts.append(f"判定:{reason}")
                if profile_info:
                    memo_parts.append(profile_info[:140])
                memo_str = " / ".join(memo_parts)
                src_str = f"AI選別抽出: {source_label or datetime.now().strftime('%Y-%m-%d %H:%M')}"

                new_vals = [f"@{clean_name}", dest_url, "", "未送信", memo_str, src_str]
                last_data_row = 1
                scan_cols = max(6, min(sheet.max_column, 10))
                for r_chk in range(2, sheet.max_row + 1):
                    if any(sheet.cell(row=r_chk, column=c_chk).value not in (None, "") for c_chk in range(1, scan_cols + 1)):
                        last_data_row = r_chk
                write_row = last_data_row + 1
                for c_i, val_i in enumerate(new_vals, start=1):
                    sheet.cell(row=write_row, column=c_i, value=val_i)
                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_file)
                wb.close()
                return True, "ADDED"
            except PermissionError:
                time.sleep(1.0)
            except Exception as e:
                return False, f"ERROR:{e}"
        return False, "PERMISSION_ERROR"

    def load_targets(self, limit: int = 0, target_path_override: str = None) -> list[dict]:
        """「アカウント名.xlsx」のターゲットシートが存在する場合のみ未処理ターゲット一覧を読込"""
        target_file = target_path_override or self.target_list_path
        if not os.path.exists(target_file):
            return []
        try:
            wb = self._safe_load_workbook(target_file, read_only=True)
            sheet = self._get_target_sheet(wb)
            if sheet is None:
                wb.close()
                return []
            rows = list(sheet.iter_rows(values_only=True))
            wb.close()
        except Exception as e:
            print(f"⚠️ ターゲット読み込み警告 ({target_file}): {e}")
            return []

        if not rows or len(rows) < 2:
            return []

        headers = [str(h).strip() if h is not None else f"col_{i}" for i, h in enumerate(rows[0])]
        
        name_idx = 0
        display_idx = None
        msg_idx = None
        status_idx = None
        url_idx = 1 if len(headers) > 1 else None

        for idx, h in enumerate(headers):
            h_clean = h.replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(k in h_clean for k in ["表示名", "お名前", "名前"]):
                display_idx = idx
            elif any(k in h_clean for k in ["アカウント名", "ユーザー名", "screenname", "ターゲット", "target", "id"]):
                name_idx = idx
            elif any(k in h_clean for k in ["個別メッセージ", "メッセージ", "dm内容", "dm本文", "dm文面", "文面", "dm", "message", "content", "送信内容"]):
                msg_idx = idx
            elif any(k in h_clean for k in ["ステータス", "状態", "status"]):
                status_idx = idx
            elif any(k in h_clean for k in ["url", "link"]):
                url_idx = idx

        targets = []
        for row in rows[1:]:
            if not row or not any(row):
                continue
            raw_name = str(row[name_idx] or "").strip()
            clean_name = normalize_screen_name(raw_name)
            if not clean_name and url_idx is not None and len(row) > url_idx:
                clean_name = normalize_screen_name(str(row[url_idx] or ""))
            if not clean_name or is_placeholder_target(clean_name):
                continue

            status = str(row[status_idx] or "").strip() if status_idx is not None and len(row) > status_idx else "未送信"
            custom_msg = str(row[msg_idx] or "").strip() if msg_idx is not None and len(row) > msg_idx else ""
            raw_url = str(row[url_idx] or "").strip() if url_idx is not None and len(row) > url_idx else ""
            target_url = raw_url if ("/status/" in raw_url or "x.com" in raw_url or "twitter.com" in raw_url) else f"https://x.com/{clean_name}"
            tweet_url = raw_url if "/status/" in raw_url else ""

            display_name = str(row[display_idx] or "").strip() if display_idx is not None and len(row) > display_idx else ""
            if not display_name and raw_name and not raw_name.startswith("@") and normalize_screen_name(raw_name).lower() != clean_name.lower():
                display_name = raw_name

            if status in ["", "未送信", "None", "none", "未処理"]:
                targets.append({
                    "アカウント名": clean_name,
                    "ターゲットURL": target_url,
                    "ツイートURL": tweet_url,
                    "個別メッセージ": custom_msg,
                    "ステータス": status,
                    "表示名": display_name
                })
                if limit > 0 and len(targets) >= limit:
                    break

        return targets

    def update_target_status(self, screen_name: str, status: str, detail: str = "", target_path_override: str = None):
        """「アカウント名.xlsx」の該当ユーザーのステータス列・処理日時を更新"""
        clean_target = normalize_screen_name(screen_name).lower()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        target_file = target_path_override or self.target_list_path
        if not os.path.exists(target_file):
            return

        for attempt in range(5):
            try:
                wb = openpyxl.load_workbook(target_file)
                sheet = self._get_target_sheet(wb)
                if sheet is None:
                    wb.close()
                    return
                
                # ヘッダー特定
                name_col = 1
                status_col = None
                date_col = None
                detail_col = None

                for col_idx, cell in enumerate(sheet[1], start=1):
                    val = str(cell.value or "").strip()
                    if "アカウント名" in val or "ユーザー名" in val or "screen_name" in val:
                        name_col = col_idx
                    elif "ステータス" in val:
                        status_col = col_idx
                    elif "日時" in val:
                        date_col = col_idx
                    elif "詳細" in val or "備考" in val:
                        detail_col = col_idx

                if not status_col:
                    status_col = sheet.max_column + 1
                    sheet.cell(row=1, column=status_col, value="ステータス")

                for row_idx in range(2, sheet.max_row + 1):
                    val = normalize_screen_name(str(sheet.cell(row=row_idx, column=name_col).value or "")).lower()
                    if val == clean_target:
                        sheet.cell(row=row_idx, column=status_col, value=status)
                        if date_col:
                            sheet.cell(row=row_idx, column=date_col, value=now_str)
                        if detail_col and detail:
                            sheet.cell(row=row_idx, column=detail_col, value=detail)
                        break

                normalize_workbook_styles(wb, repair_buffer_rows=True)
                wb.save(target_file)
                wb.close()
                return
            except PermissionError:
                time.sleep(1.0)
            except Exception as e:
                print(f"⚠️ Excelステータス更新警告: {e}")
                break

    def load_target_limit(self, default: int = 15, target_path_override: str = None) -> int:
        """「アカウント情報.xlsx」または「アカウント名.xlsx」からターゲット件数設定を柔軟に取得"""
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [self.account_config_path, target_file, self.target_list_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if not os.path.exists(path):
                continue
            try:
                wb = self._safe_load_workbook(path, read_only=True)
                for sname in wb.sheetnames:
                    sheet = wb[sname]
                    rows = list(sheet.iter_rows(values_only=True))
                    if not rows:
                        continue
                    # 1. ヘッダー行から「ターゲット件数」「送信件数」列を探索
                    if len(rows) >= 2:
                        headers = [str(h or "").replace(" ", "").replace("　", "") for h in rows[0]]
                        for col_idx, h in enumerate(headers):
                            if any(k in h for k in ["ターゲット件数", "ターゲット数", "送信件数", "目標件数", "上限件数", "処理件数", "目標上限", "送信上限", "件数"]):
                                for r in rows[1:]:
                                    if r and len(r) > col_idx and r[col_idx] is not None:
                                        try:
                                            val = int(float(str(r[col_idx]).strip()))
                                            if val > 0:
                                                wb.close()
                                                return val
                                        except:
                                            pass
                    # 2. 縦並びのキー・バリュー設定行を探索
                    for r in rows:
                        if r and len(r) >= 2 and r[0] and r[1] is not None:
                            k_str = str(r[0]).replace(" ", "").replace("　", "")
                            if any(k in k_str for k in ["ターゲット件数", "送信件数", "目標件数", "処理件数"]):
                                try:
                                    val = int(float(str(r[1]).strip()))
                                    if val > 0:
                                        wb.close()
                                        return val
                                except:
                                    pass
                wb.close()
            except Exception:
                pass
        return default

    def _find_sent_log_sheet_from_wb(self, wb):
        """「送信ログ」シートを探索して返す（未存在時は None）"""
        if wb is None:
            return None
        for cand in ("送信ログ", "送信履歴"):
            if cand in wb.sheetnames:
                return wb[cand]
        for sname in wb.sheetnames:
            sn = str(sname or "").replace(" ", "").replace("　", "").replace("_", "").lower()
            if sn in ("送信ログ", "送信履歴", "sentlog", "sentlogs"):
                return wb[sname]
        return None

    @staticmethod
    def _detect_sent_log_header_row(ws) -> int:
        """「送信ログ」シートの列見出し行（1-indexed: 新3行目 / 旧1行目）を自動検出"""
        if ws is None:
            return 1
        max_scan = min(6, max(1, getattr(ws, "max_row", 1) or 1))
        for r_i in range(1, max_scan + 1):
            c1 = str(ws.cell(row=r_i, column=1).value or "").strip()
            c2 = str(ws.cell(row=r_i, column=2).value or "").strip()
            if c1 in ("ID", "送信日時") or "アクション種別" in c2:
                return r_i
        return 1

    def ensure_sent_log_sheet(self, wb):
        """「送信ログ」シートが無ければ新8列仕様で作成し、ヘッダーと列幅を整備して返す"""
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        ws = self._find_sent_log_sheet_from_wb(wb)
        headers = ["ID", "アクション種別", "対象URL", "送信本文", "生成方式/使用AI", "ステータス", "送信完了日時", "削除完了日時"]
        widths = [20, 16, 40, 58, 26, 14, 20, 20]
        if ws is None:
            ws = wb.create_sheet(title="送信ログ")
            try:
                ws.sheet_properties.tabColor = "0284C7"
            except Exception:
                pass
            thin_hdr = Side(border_style="thin", color="94A3B8")
            border_hdr = Border(left=thin_hdr, right=thin_hdr, top=thin_hdr, bottom=thin_hdr)
            for idx, (h, w) in enumerate(zip(headers, widths), start=1):
                c = ws.cell(row=1, column=idx, value=h)
                c.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                c.fill = PatternFill(start_color="0369A1", end_color="0369A1", fill_type="solid")
                c.alignment = Alignment(horizontal="center" if idx in (2, 5, 6, 7, 8) else "left", vertical="center", wrap_text=True)
                c.border = border_hdr
                col_letter = openpyxl.utils.get_column_letter(idx)
                ws.column_dimensions[col_letter].width = w
            ws.row_dimensions[1].height = 26
            ws.freeze_panes = "A2"
        return ws

    def append_sent_log(
        self,
        target_path_override: str = None,
        action_type: str = "",
        target_id: str = "",
        target_url: str = "",
        sent_text: str = "",
        gen_mode: str = "",
        ai_label: str = "",
        result: str = "SUCCESS",
        memo: str = "",
        scheduled_delete_at: str = "",
    ) -> bool:
        """Excelの「送信ログ」シートへ1件送信ログを追記（新8列仕様・旧9列互換 / PermissionError時は安全スキップ）"""
        from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
        target_file = target_path_override or self.target_list_path
        if not target_file or not os.path.exists(target_file):
            return False

        clean_target = normalize_screen_name(target_id or "") or str(target_id or "").strip().lstrip("@")
        target_disp = f"@{clean_target}" if clean_target else ""
        ts_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        act_str = str(action_type or "").strip()
        url_str = str(target_url or "").strip()
        body_str = str(sent_text or "").strip()
        gm_str = str(gen_mode or "").strip()
        ai_str = str(ai_label or "").strip()
        if gm_str and ai_str:
            gen_ai_disp = f"{gm_str} ({ai_str})"
        else:
            gen_ai_disp = gm_str or ai_str
        res_str = str(result or "SUCCESS").strip()
        sched_str = str(scheduled_delete_at or "").strip()
        memo_str = str(memo or "").strip()

        wb = None
        for attempt in range(3):
            try:
                wb = openpyxl.load_workbook(target_file)
                ws = self.ensure_sent_log_sheet(wb)
                hdr_row = self._detect_sent_log_header_row(ws)
                h0 = str(ws.cell(row=hdr_row, column=1).value or "").strip()
                is_legacy_9col = (h0 == "送信日時")
                col_cnt = 9 if is_legacy_9col else 8
                last_row = hdr_row
                for r_idx in range(ws.max_row, hdr_row - 1, -1):
                    if any(ws.cell(row=r_idx, column=c_i).value not in (None, "") for c_i in range(1, col_cnt + 1)):
                        last_row = r_idx
                        break
                next_row = max(hdr_row + 1, last_row + 1)

                if is_legacy_9col:
                    row_vals = [ts_str, act_str, target_disp, url_str, body_str, gm_str, ai_str, res_str, memo_str]
                    for c_idx, val in enumerate(row_vals, start=1):
                        cell = ws.cell(row=next_row, column=c_idx, value=val)
                        cell.font = Font(name="Meiryo UI", size=10, bold=(c_idx in (2, 3, 6, 8)), color="1E293B")
                        cell.alignment = Alignment(horizontal=("center" if c_idx in (6, 8) else "left"), vertical="center", wrap_text=True)
                else:
                    row_vals = [target_disp, act_str, url_str, body_str, gen_ai_disp, res_str, ts_str, sched_str]
                    col_styles = [
                        ("FFFFFF", "left", True),
                        ("E0F2FE", "center", True),
                        ("F8FAFC", "left", False),
                        ("FFFFFF", "left", False),
                        ("FAF5FF", "center", True),
                        ("ECFDF5", "center", True),
                        ("F0F9FF", "center", False),
                        ("FFF1F2", "center", False),
                    ]
                    thin_c = Side(border_style="thin", color="CBD5E1")
                    border_c = Border(left=thin_c, right=thin_c, top=thin_c, bottom=thin_c)
                    for c_idx, (val, (bg_hex, h_align, is_b)) in enumerate(zip(row_vals, col_styles), start=1):
                        cell = ws.cell(row=next_row, column=c_idx, value=val)
                        cell.font = Font(name="Meiryo UI", size=10, bold=is_b, color="1E293B")
                        cell.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
                        cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
                        cell.border = border_c

                ws.row_dimensions[next_row].height = 28 if "\n" not in body_str and len(body_str) <= 45 else 46
                wb.save(target_file)
                wb.close()
                wb = None
                return True
            except PermissionError:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
                    wb = None
                if attempt < 2:
                    time.sleep(0.5)
                continue
            except Exception:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
                return False
        return False

    def update_sent_log_deleted_at(
        self,
        target_path_override: str = None,
        action_type: str = "",
        target_id: str = "",
        target_url: str = "",
        own_post_url: str = "",
        deleted_at: str = "",
    ) -> bool:
        """自動削除完了時に「送信ログ」の該当行（削除完了日時 列）へ日時を追記"""
        from openpyxl.styles import Font, Alignment
        target_file = target_path_override or self.target_list_path
        if not target_file or not os.path.exists(target_file):
            return False

        del_ts = str(deleted_at or "").strip() or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        act_raw = str(action_type or "").strip().lower()
        act_aliases: set[str] = set()
        if act_raw in ("reply", "reply_ai", "リプライ"):
            act_aliases = {"reply", "reply_ai", "リプライ", "受信リプ返信"}
        elif act_raw in ("quote", "quote_ai", "引用rt", "引用リツイート"):
            act_aliases = {"quote", "quote_ai", "引用rt", "引用リツイート"}
        elif act_raw:
            act_aliases = {act_raw}

        def _norm_status_url(raw_u: str) -> str:
            s = str(raw_u or "").strip()
            if not s:
                return ""
            s = s.split("?")[0].split("#")[0].rstrip("/")
            m = re.search(r"(?:x|twitter)\.com/([^/]+)/status/(\d+)", s, re.IGNORECASE)
            if m:
                return f"https://x.com/{m.group(1)}/status/{m.group(2)}".lower()
            return s.replace("twitter.com/", "x.com/").lower()

        norm_target_u = _norm_status_url(target_url) if target_url else ""
        norm_own_u = _norm_status_url(own_post_url) if own_post_url else ""
        clean_tid = normalize_screen_name(target_id or "") or str(target_id or "").strip().lstrip("@")
        target_disp_low = f"@{clean_tid}".lower() if clean_tid else ""

        wb = None
        for attempt in range(3):
            try:
                wb = openpyxl.load_workbook(target_file)
                ws = self._find_sent_log_sheet_from_wb(wb)
                if ws is None:
                    wb.close()
                    return False

                hdr_row = self._detect_sent_log_header_row(ws)
                headers = [str(ws.cell(row=hdr_row, column=c).value or "").replace(" ", "").replace("　", "").lower() for c in range(1, max(8, ws.max_column) + 1)]
                idx_id = next((i + 1 for i, h in enumerate(headers) if h == "id"), 1)
                idx_act = next((i + 1 for i, h in enumerate(headers) if "アクション" in h or "種別" in h), 2)
                idx_url = next((i + 1 for i, h in enumerate(headers) if "対象url" in h or "url" in h), 3)
                idx_del = next((i + 1 for i, h in enumerate(headers) if "削除完了日時" in h or "削除予定日時" in h or "削除日時" in h), 8)

                matched_row = None
                for r_idx in range(ws.max_row, hdr_row, -1):
                    r_act = str(ws.cell(row=r_idx, column=idx_act).value or "").strip().lower()
                    if act_aliases and r_act and r_act not in act_aliases:
                        continue
                    r_url_raw = str(ws.cell(row=r_idx, column=idx_url).value or "").strip()
                    r_url_norm = _norm_status_url(r_url_raw) if r_url_raw else ""
                    if norm_target_u and r_url_norm and r_url_norm == norm_target_u:
                        matched_row = r_idx
                        break
                    if norm_own_u and r_url_norm and r_url_norm == norm_own_u:
                        matched_row = r_idx
                        break
                    if not norm_target_u and target_disp_low:
                        r_id_v = str(ws.cell(row=r_idx, column=idx_id).value or "").strip().lower()
                        if r_id_v == target_disp_low:
                            matched_row = r_idx
                            break

                if matched_row is None:
                    wb.close()
                    return False

                c_del = ws.cell(row=matched_row, column=idx_del, value=del_ts)
                c_del.font = Font(name="Meiryo UI", size=10, bold=False, color="1E293B")
                c_del.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                wb.save(target_file)
                wb.close()
                wb = None
                return True
            except PermissionError:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
                    wb = None
                if attempt < 2:
                    time.sleep(0.5)
                continue
            except Exception:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
                return False
        return False

    def load_recent_sent_texts_from_excel(
        self,
        target_path_override: str = None,
        action_type: str = "",
        limit: int = 20,
    ) -> list[str]:
        """Excel「送信ログ」シートから直近の送信本文（新しい順・重複除外）を取得"""
        target_file = target_path_override or self.target_list_path
        if not target_file or not os.path.exists(target_file):
            return []

        lim = max(1, int(limit or 20))
        act_raw = str(action_type or "").strip().lower()
        act_aliases: set[str] = set()
        if act_raw:
            if act_raw in ("dm",):
                act_aliases = {"dm", "受信dm返信"}
            elif act_raw in ("reply", "reply_ai", "リプライ"):
                act_aliases = {"reply", "reply_ai", "リプライ", "受信リプ返信"}
            elif act_raw in ("quote", "quote_ai", "引用rt", "引用リツイート"):
                act_aliases = {"quote", "quote_ai", "引用rt", "引用リツイート"}
            elif act_raw in ("incoming_dm", "受信dm返信"):
                act_aliases = {"受信dm返信", "dm"}
            elif act_raw in ("incoming_reply", "受信リプ返信"):
                act_aliases = {"受信リプ返信", "リプライ", "reply"}
            else:
                act_aliases = {act_raw}

        wb = None
        try:
            wb = self._safe_load_workbook(target_file, read_only=True)
            ws = self._find_sent_log_sheet_from_wb(wb)
            if ws is None:
                wb.close()
                return []
            rows = list(ws.iter_rows(values_only=True))
            wb.close()
            wb = None
            if len(rows) < 2:
                return []

            hdr_idx = 0
            for r_i, rv in enumerate(rows[:6]):
                if not rv:
                    continue
                c0 = str(rv[0] or "").strip()
                c1 = str(rv[1] or "").strip() if len(rv) > 1 else ""
                if c0 in ("ID", "送信日時") or "アクション種別" in c1:
                    hdr_idx = r_i
                    break

            headers = [str(h or "").replace(" ", "").replace("　", "").lower() for h in rows[hdr_idx]]
            idx_act = next((i for i, h in enumerate(headers) if "アクション" in h or "種別" in h), 1)
            idx_body = next((i for i, h in enumerate(headers) if "送信本文" in h or "本文" in h or "メッセージ" in h), 3)
            idx_res = next((i for i, h in enumerate(headers) if "ステータス" in h or "結果" in h), 5)

            collected: list[str] = []
            seen: set[str] = set()
            for r in reversed(rows[hdr_idx + 1:]):
                if not r or len(r) <= idx_body:
                    continue
                body = str(r[idx_body] or "").strip()
                if not body:
                    continue
                if len(r) > idx_res and r[idx_res] is not None:
                    r_stat = str(r[idx_res] or "").strip().upper()
                    if r_stat and any(bad in r_stat for bad in ("FAILED", "ERROR", "SKIP", "REJECTED")):
                        continue
                try:
                    from ai_generator import AIGenerator
                    if AIGenerator.detect_skip_response(body)[0] or AIGenerator.detect_ai_refusal_response(body)[0]:
                        continue
                except Exception:
                    pass
                if act_aliases and len(r) > idx_act:
                    row_act = str(r[idx_act] or "").strip().lower()
                    if row_act and row_act not in act_aliases:
                        continue
                if body not in seen:
                    seen.add(body)
                    collected.append(body)
                    if len(collected) >= lim:
                        break
            return collected
        except Exception:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass
            return []


# ==============================================================================
# ポータブルアカウント移行 (.zip 書き出し / 取り込み・DPAPI再バインド連携)
# ==============================================================================

_EXPORT_CACHE_DIR_NAMES = {
    "cache",
    "cache_data",
    "code cache",
    "gpucache",
    "grshadercache",
    "dawncache",
    "dawngraphitecache",
    "dawnwebgpucache",
    "graphiteDawncache".lower(),
    "shadercache",
    "crashpad",
    "media cache",
    "browsermetrics",
    "component_crx_cache",
    "extensions_crx_cache",
}

_MIGRATION_LOCK_FILE_NAMES = {
    "singletonlock",
    "singletoncookie",
    "singletonsocket",
    "lockfile",
}


def _sanitize_migration_id(val: str) -> str:
    clean = normalize_screen_name(val)
    if not clean:
        clean = re.sub(r'[\\/*?:"<>|]', "_", str(val or "").strip())
    return clean or "unknown_account"


def _json_safe_value(v):
    if v is None:
        return ""
    if isinstance(v, (bool, int, float, str)):
        return v
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    return str(v)


def _should_skip_profile_relpath(rel_parts: tuple[str, ...], is_dir: bool = False) -> bool:
    """書き出し時にプロファイルから除外するキャッシュ・ロック・一時フラグを判定"""
    if not rel_parts:
        return False
    low_parts = [p.lower() for p in rel_parts]
    fname_low = low_parts[-1]

    if is_dir:
        if fname_low in _EXPORT_CACHE_DIR_NAMES:
            return True
        if len(low_parts) >= 2 and low_parts[-2] == "service worker" and fname_low in ("cachestorage", "scriptcache"):
            return True
        return False

    if fname_low in _MIGRATION_LOCK_FILE_NAMES or fname_low in (".portable_needs_rebind", ".portable_needs_warmup", ".active_session.lock"):
        return True
    if fname_low.endswith(".tmp") or fname_low.endswith(".lock"):
        return True
    # 親ディレクトリがいずれかのキャッシュディレクトリの場合も除外
    for i, part in enumerate(low_parts[:-1]):
        if part in _EXPORT_CACHE_DIR_NAMES:
            return True
        if i + 1 < len(low_parts[:-1]) and part == "service worker" and low_parts[i + 1] in ("cachestorage", "scriptcache"):
            return True
    return False


def _is_dpapi_cookie_relpath(rel_parts: tuple[str, ...]) -> bool:
    """Windows DPAPI 暗号化が紐づくローカル Cookies SQLite DB か判定（取り込み時スキップ・除去用）"""
    if not rel_parts:
        return False
    low_parts = [p.lower() for p in rel_parts]
    fname = low_parts[-1]
    if fname not in ("cookies", "cookies-journal"):
        return False
    if len(low_parts) >= 2 and (low_parts[0] == "default" or low_parts[0].startswith("profile ")):
        if len(low_parts) == 2 or (len(low_parts) == 3 and low_parts[1] == "network"):
            return True
    return False


def _cleanup_target_dpapi_cookies_and_locks(profile_dir: str) -> list[str]:
    removed = []
    if not profile_dir or not os.path.isdir(profile_dir):
        return removed
    for lname in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
        lp = os.path.join(profile_dir, lname)
        if os.path.exists(lp) or os.path.islink(lp):
            try:
                os.remove(lp)
                removed.append(lname)
            except Exception:
                pass
    subdirs = ["Default"]
    try:
        for e in os.listdir(profile_dir):
            if e.startswith("Profile ") and os.path.isdir(os.path.join(profile_dir, e)):
                subdirs.append(e)
    except Exception:
        pass
    for sub in subdirs:
        for rel in (
            os.path.join(sub, "Cookies"),
            os.path.join(sub, "Cookies-journal"),
            os.path.join(sub, "Network", "Cookies"),
            os.path.join(sub, "Network", "Cookies-journal"),
        ):
            cp = os.path.join(profile_dir, rel)
            if os.path.isfile(cp) or os.path.islink(cp):
                try:
                    os.remove(cp)
                    removed.append(rel.replace("\\", "/"))
                except Exception:
                    pass
    return removed


def has_profile_active_locks(base_dir: str, account_id: str) -> list[str]:
    """対象アカウントのプロファイルにブラウザ起動中ロックが存在するか確認"""
    clean_id = _sanitize_migration_id(account_id)
    hits = []
    for folder_root in ("browser_profiles", "chrome_profiles"):
        pdir = os.path.join(base_dir, folder_root, clean_id)
        if os.path.isdir(pdir):
            for lname in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"):
                lp = os.path.join(pdir, lname)
                if os.path.exists(lp) or os.path.islink(lp):
                    hits.append(lp)
    return hits


def _resolve_profile_dir_for_account(base_dir: str, account_id: str) -> str:
    clean_id = _sanitize_migration_id(account_id)
    for folder_root in ("browser_profiles", "chrome_profiles"):
        cand = os.path.join(base_dir, folder_root, clean_id)
        if os.path.isdir(cand):
            return cand
    return os.path.join(base_dir, "browser_profiles", clean_id)


def _find_dedicated_excel_for_account(base_dir: str, account_id: str) -> tuple[str, bool]:
    """(excel_path, is_shared_template) を返す。個別Excelが無ければアカウント名.xlsxを参照"""
    clean_id = _sanitize_migration_id(account_id)
    raw_clean = str(account_id or "").strip().lstrip("@")
    if os.path.isdir(base_dir):
        try:
            for fname in os.listdir(base_dir):
                if fname.lower().endswith(".xlsx") and not fname.startswith("~$") and fname != "アカウント情報.xlsx":
                    stem = os.path.splitext(fname)[0].lstrip("@").strip().lower()
                    if clean_id and stem == clean_id.lower():
                        return os.path.join(base_dir, fname), False
                    if raw_clean and stem == raw_clean.lower():
                        return os.path.join(base_dir, fname), False
                    for prefix in ("アカウント名_", "アカウント_", "target_", "targets_"):
                        if clean_id and stem == f"{prefix}{clean_id.lower()}":
                            return os.path.join(base_dir, fname), False
        except Exception:
            pass
    for shared_name in ("アカウント名.xlsx", "アカウント名情報.xlsx"):
        sp = os.path.join(base_dir, shared_name)
        if os.path.isfile(sp):
            return sp, True
    return "", False


def _find_account_db_file(base_dir: str, account_id: str) -> str:
    clean_id = _sanitize_migration_id(account_id)
    for folder_name in ("dbフォルダ", "db", "dbs"):
        db_dir = os.path.join(base_dir, folder_name)
        if not os.path.isdir(db_dir):
            continue
        for fname in os.listdir(db_dir):
            if fname.lower().endswith(".db"):
                stem = os.path.splitext(fname)[0].lstrip("@").strip().lower()
                if stem == clean_id.lower():
                    return os.path.join(db_dir, fname)
    return ""


def _find_account_asset_dirs(base_dir: str, account_id: str) -> list[tuple[str, str]]:
    """アカウント専用の画像・添付フォルダがあれば [(abs_path, rel_path_from_base)] を返す"""
    clean_id = _sanitize_migration_id(account_id)
    cands = [
        os.path.join("images", clean_id),
        os.path.join("image", clean_id),
        os.path.join("画像", clean_id),
        os.path.join("画像フォルダ", clean_id),
        os.path.join("media", clean_id),
        os.path.join("attachments", clean_id),
        f"{clean_id}_images",
    ]
    found = []
    seen = set()
    for rel in cands:
        abs_p = os.path.join(base_dir, rel)
        if os.path.isdir(abs_p):
            rp = os.path.realpath(abs_p)
            if rp not in seen:
                seen.add(rp)
                found.append((abs_p, rel.replace("\\", "/")))
    return found


def _safe_zip_resolve(dest_dir: str, member_rel_path: str, zip_info: zipfile.ZipInfo = None) -> str:
    """
    Zip Slip / ディレクトリトラバーサル / シンボリックリンク展開攻撃を完全防御。
    不正なパスの場合は ValueError を送出する。
    """
    if zip_info is not None:
        unix_mode = (zip_info.external_attr >> 16) & 0o170000
        if unix_mode == stat.S_IFLNK:
            raise ValueError(f"シンボリックリンクエントリはセキュリティ保護のため拒否されました: {member_rel_path}")

    raw = str(member_rel_path or "")
    if not raw or "\x00" in raw:
        raise ValueError(f"不正なZIPパスです: {raw!r}")

    norm = raw.replace("\\", "/")
    if norm.startswith("/") or norm.startswith("//") or re.match(r"^[A-Za-z]:", norm):
        raise ValueError(f"絶対パスまたはドライブ指定を含むZIPエントリは拒否されました (Zip Slip防止): {member_rel_path}")

    parts = [p for p in norm.split("/") if p != ""]
    if not parts:
        raise ValueError(f"空のZIPパスです: {member_rel_path}")

    for seg in parts:
        if seg in (".", ".."):
            raise ValueError(f"上位ディレクトリ参照(..)を含む不正ZIPパスを検知しました (Zip Slip防止): {member_rel_path}")

    real_dest = os.path.realpath(dest_dir)
    target_path = os.path.join(real_dest, *parts)
    real_target = os.path.realpath(target_path)
    if os.path.commonpath([real_dest, real_target]) != real_dest or real_target == real_dest:
        raise ValueError(f"展開先フォルダ外への書き込みを検知したため中止しました (Zip Slip防止): {member_rel_path}")
    return target_path


def _normalize_migrated_path_value(val: str, base_dir: str, clean_id: str) -> str:
    """Excelや設定値内に旧環境の絶対パスが含まれていた場合、現環境のパスへ自動補正"""
    if not isinstance(val, str) or not val.strip():
        return val
    s = val.strip()
    m_prof = re.search(r'(?:[A-Za-z]:[\\/]|/)[^\r\n"\']*?[\\/](?:browser_profiles|chrome_profiles)[\\/]([^\\/\r\n]+)', s, re.IGNORECASE)
    if m_prof:
        target_prof = m_prof.group(1) or clean_id
        new_prof = os.path.join(base_dir, "browser_profiles", target_prof)
        return re.sub(
            r'(?:[A-Za-z]:[\\/]|/)[^\r\n"\']*?[\\/](?:browser_profiles|chrome_profiles)[\\/][^\\/\r\n]+',
            new_prof.replace("\\", "\\\\"),
            s,
            flags=re.IGNORECASE,
        )
    return val


def _normalize_excel_paths_after_import(excel_path: str, base_dir: str, clean_id: str) -> int:
    """取り込んだアカウント用Excel内の旧環境プロファイル/画像フォルダパスを現環境に合わせて自動補正"""
    if not excel_path or not os.path.isfile(excel_path):
        return 0
    changed = 0
    try:
        wb = openpyxl.load_workbook(excel_path)
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and (
                        "browser_profiles" in cell.value.lower() or "chrome_profiles" in cell.value.lower()
                    ):
                        if cell.value.startswith("="):
                            continue
                        updated = _normalize_migrated_path_value(cell.value, base_dir, clean_id)
                        if updated != cell.value:
                            cell.value = updated
                            changed += 1
        did_style = normalize_workbook_styles(wb, repair_buffer_rows=True)
        if changed > 0 or did_style:
            wb.save(excel_path)
        wb.close()
    except Exception:
        pass
    return changed


def export_account_package(base_dir: str, account_id: str, dest_zip_path: str, account_row: dict = None) -> dict:
    """
    1アカウント分のプロファイル（profile/・portable_session.json含む・キャッシュ/ロック除外）と
    account_manifest.json だけを .zip に書き出す。
    """
    if not account_id or not str(account_id).strip():
        raise ValueError("書き出し対象のアカウントIDが指定されていません。")
    if not dest_zip_path:
        raise ValueError("書き出し先のZIPファイルパスが指定されていません。")

    raw_account_id = str(account_id).strip()
    clean_id = _sanitize_migration_id(raw_account_id)
    cfg_mgr = ConfigManager(base_dir=base_dir)

    # アカウント設定行を取得
    if account_row is None:
        try:
            for row in cfg_mgr.load_accounts():
                cand_id = ""
                for k, v in row.items():
                    if k and v is not None and str(v).strip():
                        kc = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                        if any(m in kc for m in ("アカウントid", "アカウント名", "ユーザー名", "アカウント", "id")):
                            cand_id = str(v).strip()
                            break
                if _sanitize_migration_id(cand_id).lower() == clean_id.lower():
                    account_row = row
                    raw_account_id = cand_id or raw_account_id
                    break
        except Exception:
            account_row = {}

    serialized_row = {}
    if isinstance(account_row, dict):
        for k, v in account_row.items():
            if k is not None and str(k).strip():
                serialized_row[str(k).strip()] = _json_safe_value(v)

    profile_dir = _resolve_profile_dir_for_account(base_dir, raw_account_id)
    has_profile = os.path.isdir(profile_dir)

    portable_path = os.path.join(profile_dir, "portable_session.json")
    state_path = os.path.join(profile_dir, "storage_state.json")
    has_portable_session = False
    portable_saved_at = ""
    cookie_count = 0
    origin_count = 0
    has_storage_state = os.path.isfile(state_path) and os.path.getsize(state_path) > 10

    if os.path.isfile(portable_path) and os.path.getsize(portable_path) > 10:
        try:
            with open(portable_path, "r", encoding="utf-8") as f:
                ps = json.load(f)
            if isinstance(ps, dict):
                cookies = ps.get("cookies", []) or []
                origins = ps.get("origins", []) or []
                cookie_count = len(cookies) if isinstance(cookies, list) else 0
                origin_count = len(origins) if isinstance(origins, list) else 0
                portable_saved_at = str(ps.get("saved_at") or "")
                has_portable_session = cookie_count > 0 or origin_count > 0
        except Exception:
            pass
    elif has_storage_state:
        try:
            with open(state_path, "r", encoding="utf-8") as f:
                ss = json.load(f)
            if isinstance(ss, dict):
                cookies = ss.get("cookies", []) or []
                origins = ss.get("origins", []) or []
                cookie_count = len(cookies) if isinstance(cookies, list) else 0
                origin_count = len(origins) if isinstance(origins, list) else 0
        except Exception:
            pass

    host_fp = {}
    fp_path = os.path.join(profile_dir, "fingerprint.json")
    if os.path.isfile(fp_path):
        try:
            with open(fp_path, "r", encoding="utf-8") as f:
                host_fp = json.load(f)
        except Exception:
            host_fp = {}
    if not host_fp:
        host_fp = {
            "hostname": socket.gethostname(),
            "system": platform.system(),
            "machine": platform.machine(),
            "username": getpass.getuser(),
        }

    # 保存済みパスコード取得
    passcode_val = ""
    try:
        from db_manager import get_saved_passcodes
        saved_p = get_saved_passcodes(base_dir)
        for cand_k in (raw_account_id, clean_id, clean_id.lower(), f"@{clean_id}", f"@{clean_id.lower()}"):
            if saved_p.get(cand_k):
                passcode_val = str(saved_p[cand_k]).strip()
                break
    except Exception:
        pass

    dest_dir = os.path.dirname(os.path.abspath(dest_zip_path))
    if dest_dir:
        os.makedirs(dest_dir, exist_ok=True)
    tmp_zip = dest_zip_path + ".tmp"

    profile_files_written = 0
    skipped_files = []

    try:
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
            # 1. profile/
            if has_profile:
                for walk_root, dirs, files in os.walk(profile_dir):
                    rel_dir = os.path.relpath(walk_root, profile_dir)
                    rel_dir_parts = () if rel_dir == "." else tuple(rel_dir.split(os.sep))
                    dirs[:] = [
                        d for d in sorted(dirs)
                        if not _should_skip_profile_relpath(rel_dir_parts + (d,), is_dir=True)
                    ]
                    for fname in sorted(files):
                        f_parts = rel_dir_parts + (fname,)
                        if _should_skip_profile_relpath(f_parts, is_dir=False):
                            continue
                        abs_file = os.path.join(walk_root, fname)
                        arc_name = "profile/" + "/".join(f_parts)
                        try:
                            zf.write(abs_file, arc_name)
                            profile_files_written += 1
                        except (PermissionError, FileNotFoundError, OSError) as err:
                            skipped_files.append(f"{arc_name} ({err.__class__.__name__})")

            # 2. account_manifest.json
            manifest = {
                "format_version": 2,
                "tool": "XAutoTool",
                "account_id": raw_account_id,
                "clean_id": clean_id,
                "exported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "has_portable_session": has_portable_session,
                "portable_session_saved_at": portable_saved_at,
                "has_storage_state": has_storage_state,
                "cookie_count": cookie_count,
                "origin_count": origin_count,
                "has_profile": has_profile,
                "profile_dir_name": clean_id,
                "profile_file_count": profile_files_written,
                "host_fingerprint": host_fp,
                "account_row": serialized_row,
                "passcode": passcode_val,
                "skipped_files": skipped_files,
            }
            zf.writestr("account_manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2))

        os.replace(tmp_zip, dest_zip_path)
    except Exception:
        if os.path.exists(tmp_zip):
            try:
                os.remove(tmp_zip)
            except Exception:
                pass
        raise

    return {
        "zip_path": dest_zip_path,
        "account_id": raw_account_id,
        "clean_id": clean_id,
        "has_portable_session": has_portable_session,
        "cookie_count": cookie_count,
        "origin_count": origin_count,
        "has_profile": has_profile,
        "profile_file_count": profile_files_written,
        "skipped_files": skipped_files,
        "zip_size_bytes": os.path.getsize(dest_zip_path) if os.path.isfile(dest_zip_path) else 0,
    }


def inspect_account_package(zip_path: str, base_dir: str = "") -> dict:
    """
    アカウント書き出し .zip の妥当性検証（Zip Slip含む）と account_manifest.json プレビュー情報取得
    """
    if not zip_path or not os.path.isfile(zip_path):
        raise FileNotFoundError(f"ZIPファイルが見つかりません: {zip_path}")

    with zipfile.ZipFile(zip_path, "r") as zf:
        infos = zf.infolist()
        if not infos:
            raise ValueError("ZIPファイルが空です。")

        # 全エントリに対して Zip Slip / 不正パス検証（対象は account_manifest.json と profile/ のみ）
        dummy_root = os.path.abspath(base_dir or tempfile.gettempdir())
        profile_entries = 0
        has_manifest = False
        has_portable_in_zip = False
        for info in infos:
            norm = str(info.filename or "").replace("\\", "/")
            if norm.endswith("/"):
                # ディレクトリエントリでも上位参照や絶対パスは拒否
                if norm.strip("/"):
                    _safe_zip_resolve(dummy_root, norm.rstrip("/"), zip_info=info)
                continue
            _safe_zip_resolve(dummy_root, norm, zip_info=info)
            if norm == "account_manifest.json":
                has_manifest = True
            elif norm.startswith("profile/"):
                profile_entries += 1
                if norm == "profile/portable_session.json":
                    has_portable_in_zip = True

        if not has_manifest:
            raise ValueError("account_manifest.json が見つかりません。このツールで書き出したアカウントZIPファイルを選択してください。")

        try:
            manifest = json.loads(zf.read("account_manifest.json").decode("utf-8"))
        except Exception as e:
            raise ValueError(f"account_manifest.json の読み込みに失敗しました: {e}")

        if not isinstance(manifest, dict):
            raise ValueError("account_manifest.json の形式が不正です。")

        clean_id = _sanitize_migration_id(manifest.get("clean_id") or manifest.get("account_id") or "")
        if not clean_id or clean_id == "unknown_account":
            raise ValueError("account_manifest.json に有効なアカウントIDが含まれていません。")

        cookie_count = int(manifest.get("cookie_count") or 0)
        origin_count = int(manifest.get("origin_count") or 0)
        has_portable = bool(manifest.get("has_portable_session")) or has_portable_in_zip

        if has_portable_in_zip and cookie_count == 0:
            try:
                ps_data = json.loads(zf.read("profile/portable_session.json").decode("utf-8"))
                cookie_count = len(ps_data.get("cookies", []) or [])
                origin_count = len(ps_data.get("origins", []) or [])
                has_portable = cookie_count > 0 or origin_count > 0
            except Exception:
                pass

    conflicts = {
        "existing_profile": False,
        "existing_account_row": False,
    }
    if base_dir and os.path.isdir(base_dir):
        conflicts["existing_profile"] = os.path.isdir(os.path.join(base_dir, "browser_profiles", clean_id))
        try:
            acc_cfg = os.path.join(base_dir, "アカウント情報.xlsx")
            if os.path.isfile(acc_cfg):
                for row in ConfigManager(base_dir=base_dir).load_accounts():
                    cid = ""
                    for k, v in row.items():
                        if k and v is not None and str(v).strip():
                            kc = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                            if any(m in kc for m in ("アカウントid", "アカウント名", "ユーザー名", "アカウント", "id")):
                                cid = str(v).strip()
                                break
                    if _sanitize_migration_id(cid).lower() == clean_id.lower():
                        conflicts["existing_account_row"] = True
                        break
        except Exception:
            pass

    return {
        "manifest": manifest,
        "format_version": manifest.get("format_version", 2),
        "account_id": str(manifest.get("account_id") or clean_id),
        "clean_id": clean_id,
        "exported_at": str(manifest.get("exported_at") or ""),
        "source_hostname": str((manifest.get("host_fingerprint") or {}).get("hostname") or ""),
        "has_portable_session": has_portable,
        "cookie_count": cookie_count,
        "origin_count": origin_count,
        "profile_entries": profile_entries,
        "has_account_row": bool(manifest.get("account_row")),
        "has_passcode": bool(manifest.get("passcode")),
        "conflicts": conflicts,
    }


def upsert_account_excel_row(
    base_dir: str,
    account_id: str,
    account_row: dict,
    overwrite_existing: bool = True,
) -> str:
    """
    「アカウント情報.xlsx」の「アカウント設定」シートに対し、他アカウントの行や既存列を壊さずに Upsert する。
    戻り値: 'inserted' | 'updated' | 'skipped_existing' | 'no_data'
    """
    clean_id = _sanitize_migration_id(account_id)
    if not clean_id or clean_id == "unknown_account":
        return "no_data"

    row_dict = dict(account_row or {})
    if not row_dict:
        row_dict = {"アカウントID": clean_id, "アカウント名": clean_id}

    acc_path = os.path.join(base_dir, "アカウント情報.xlsx")
    os.makedirs(base_dir, exist_ok=True)

    if not os.path.isfile(acc_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "アカウント設定"
        headers = list(row_dict.keys())
        if not any("アカウントid" in h.replace(" ", "").replace("　", "").replace("_", "").lower() for h in headers):
            headers.insert(0, "アカウントID")
        for c_idx, h in enumerate(headers, start=1):
            ws.cell(row=1, column=c_idx, value=h)
            val = row_dict.get(h, clean_id if c_idx == 1 else "")
            ws.cell(row=2, column=c_idx, value="" if val is None else val)
        normalize_workbook_styles(wb, repair_buffer_rows=True)
        wb.save(acc_path)
        wb.close()
        return "inserted"

    for attempt in range(4):
        try:
            wb = openpyxl.load_workbook(acc_path)
            break
        except PermissionError:
            if attempt == 3:
                raise
            time.sleep(0.6)

    try:
        target_sheet_name = None
        for name in wb.sheetnames:
            if "アカウント設定" in name or "X04" in name:
                target_sheet_name = name
                break
        ws = wb[target_sheet_name] if target_sheet_name else wb.active

        headers = []
        max_col = max(1, ws.max_column)
        for c_idx in range(1, max_col + 1):
            hv = ws.cell(row=1, column=c_idx).value
            headers.append(str(hv).strip() if hv is not None else "")

        if not any(headers):
            headers = list(row_dict.keys()) or ["アカウントID", "アカウントPW", "auth_token", "DMパスコード"]
            for c_idx, h in enumerate(headers, start=1):
                ws.cell(row=1, column=c_idx, value=h)

        # ヘッダーの正規化マップ
        def _norm_h(h: str) -> str:
            return str(h or "").replace(" ", "").replace("　", "").replace("_", "").lower()

        id_col_indices = [
            idx + 1 for idx, h in enumerate(headers)
            if h and any(m in _norm_h(h) for m in ("アカウントid", "アカウント名", "ユーザー名", "アカウント", "id"))
        ]
        if not id_col_indices:
            id_col_indices = [1]

        # 既存行とフッター注記行の境界探索
        ignore_ids = {"モード", "モード名", "モード名称", "番号", "1", "2", "3", "4", "5", "※備考", "※使い方", "※複数指定の例"}
        matched_row_idx = None
        first_footer_row = None
        last_account_row = 1

        for r_idx in range(2, ws.max_row + 1):
            row_vals = [ws.cell(row=r_idx, column=c).value for c in range(1, len(headers) + 1)]
            if not any(v is not None and str(v).strip() != "" for v in row_vals):
                continue
            first_non_empty = next((str(v).strip() for v in row_vals if v is not None and str(v).strip() != ""), "")
            first_clean = first_non_empty.replace(" ", "").replace("　", "").lower()
            is_footer = (
                first_clean in ignore_ids
                or first_non_empty.startswith(("【", "※", "(", "（"))
                or any(t in first_non_empty for t in ("モード設定", "モード一覧", "設定説明", "入力例", "対象取得モード"))
            )
            if is_footer:
                if first_footer_row is None:
                    first_footer_row = r_idx
                continue

            last_account_row = r_idx
            for id_c in id_col_indices:
                cell_v = ws.cell(row=r_idx, column=id_c).value
                if cell_v is not None and _sanitize_migration_id(str(cell_v)).lower() == clean_id.lower():
                    matched_row_idx = r_idx
                    break
            if matched_row_idx is not None:
                break

        # row_dict の値を各既存列にマッピングする関数
        norm_row_lookup = {_norm_h(k): v for k, v in row_dict.items() if k is not None}

        def _lookup_value_for_header(h: str):
            if not h or h.startswith("col_"):
                return None, False
            if h in row_dict:
                return row_dict[h], True
            nh = _norm_h(h)
            if nh in norm_row_lookup:
                return norm_row_lookup[nh], True
            # アカウントID <-> アカウント名 の表記ゆれ相互補完
            if any(m in nh for m in ("アカウントid", "アカウント名", "ユーザー名")):
                for alt_k in ("アカウントID", "アカウント名", "ユーザー名"):
                    if alt_k in row_dict and str(row_dict[alt_k] or "").strip():
                        return row_dict[alt_k], True
                return str(account_id or clean_id), True
            return None, False

        if matched_row_idx is not None:
            if not overwrite_existing:
                wb.close()
                return "skipped_existing"
            for c_idx, h in enumerate(headers, start=1):
                val, found = _lookup_value_for_header(h)
                if not found:
                    continue
                cur_cell = ws.cell(row=matched_row_idx, column=c_idx)
                if isinstance(cur_cell.value, str) and cur_cell.value.startswith("="):
                    continue
                cur_cell.value = val
            action_res = "updated"
        else:
            if first_footer_row is not None and first_footer_row <= last_account_row + 2:
                insert_row_idx = first_footer_row
                ws.insert_rows(insert_row_idx)
            else:
                insert_row_idx = last_account_row + 1
            for c_idx, h in enumerate(headers, start=1):
                val, found = _lookup_value_for_header(h)
                if found:
                    ws.cell(row=insert_row_idx, column=c_idx, value=val)
                elif c_idx in id_col_indices:
                    ws.cell(row=insert_row_idx, column=c_idx, value=str(account_id or clean_id))
            action_res = "inserted"

        normalize_workbook_styles(wb, repair_buffer_rows=True)
        for save_try in range(4):
            try:
                wb.save(acc_path)
                break
            except PermissionError:
                if save_try == 3:
                    raise
                time.sleep(0.6)
        return action_res
    finally:
        try:
            wb.close()
        except Exception:
            pass


def import_account_package(base_dir: str, zip_path: str, overwrite_existing: bool = True) -> dict:
    """
    アカウント書き出し .zip (account_manifest.json + profile/) を検証・展開し、以下を安全に復元する：
      - Zip Slip 完全防止
      - browser_profiles/<id>/ 復元（旧DPAPI Cookies* とロックファイルをスキップ/除去し .portable_needs_rebind を配置）
      - account_manifest.json の設定行（アカウント情報.xlsx への Upsert）および DMパスコード復元
      （※ 個別Excel / DB / 画像フォルダ等は触らず、account_manifest.json と profile のみを取り込みます）
    """
    preview = inspect_account_package(zip_path, base_dir=base_dir)
    manifest = preview["manifest"]
    raw_account_id = preview["account_id"]
    clean_id = preview["clean_id"]

    profile_dir = os.path.join(base_dir, "browser_profiles", clean_id)
    os.makedirs(profile_dir, exist_ok=True)

    # 既存プロファイルの DPAPI Cookies とロックファイルを常に先制クリーンアップ
    removed_dpapi = _cleanup_target_dpapi_cookies_and_locks(profile_dir)

    profile_restored_cnt = 0
    skipped_existing_items = []
    rebind_scheduled = False

    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            norm = str(info.filename or "").replace("\\", "/")
            if norm.endswith("/"):
                continue
            if norm == "account_manifest.json":
                continue

            # profile/ のみ復元（旧ZIPに data/ 等が含まれていても無視）
            if norm.startswith("profile/"):
                rel_sub = norm[len("profile/"):]
                if not rel_sub:
                    continue
                rel_parts = tuple(p for p in rel_sub.split("/") if p)
                if _is_dpapi_cookie_relpath(rel_parts):
                    continue
                if any(p.lower() in _MIGRATION_LOCK_FILE_NAMES for p in rel_parts):
                    continue
                if rel_parts[-1].lower() in (".portable_needs_rebind", ".portable_needs_warmup", ".active_session.lock"):
                    continue

                dest_path = _safe_zip_resolve(profile_dir, rel_sub, zip_info=info)
                if not overwrite_existing and os.path.exists(dest_path):
                    # portable_session.json がローカルに無ければ復元だけ許可
                    if rel_parts[-1].lower() != "portable_session.json":
                        skipped_existing_items.append(norm)
                        continue
                os.makedirs(os.path.dirname(dest_path), exist_ok=True)
                with zf.open(info, "r") as src, open(dest_path, "wb") as dst:
                    shutil.copyfileobj(src, dst)
                profile_restored_cnt += 1

    # 復元後のプロファイルから再度 DPAPI Cookies / ロックを除去し、再バインド予約フラグを作成
    removed_dpapi.extend(_cleanup_target_dpapi_cookies_and_locks(profile_dir))
    rebind_flag_path = os.path.join(profile_dir, ".portable_needs_rebind")
    try:
        with open(rebind_flag_path, "w", encoding="utf-8") as f:
            json.dump(
                {
                    "reason": "zip_import",
                    "account_id": raw_account_id,
                    "clean_id": clean_id,
                    "source_hostname": preview.get("source_hostname", ""),
                    "imported_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                },
                f,
                ensure_ascii=False,
                indent=2,
            )
        rebind_scheduled = True
    except Exception:
        rebind_scheduled = False

    warmup_flag_path = os.path.join(profile_dir, ".portable_needs_warmup")
    warmup_scheduled = False
    try:
        with open(warmup_flag_path, "w", encoding="utf-8") as f:
            json.dump(
                {
                    "reason": "zip_import",
                    "account_id": raw_account_id,
                    "clean_id": clean_id,
                    "source_hostname": preview.get("source_hostname", ""),
                    "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                },
                f,
                ensure_ascii=False,
                indent=2,
            )
        warmup_scheduled = True
    except Exception:
        warmup_scheduled = False

    # DMパスコード復元
    passcode_restored = False
    passcode_val = str(manifest.get("passcode") or "").strip()
    if passcode_val:
        try:
            from db_manager import save_account_passcode
            passcode_restored = save_account_passcode(base_dir, raw_account_id, passcode_val)
        except Exception:
            passcode_restored = False

    # アカウント情報.xlsx への Upsert
    account_row = manifest.get("account_row")
    if isinstance(account_row, dict):
        cleaned_row = {
            k: _normalize_migrated_path_value(v, base_dir, clean_id) if isinstance(v, str) else v
            for k, v in account_row.items()
        }
    else:
        cleaned_row = {"アカウントID": raw_account_id}
    excel_upsert_status = upsert_account_excel_row(
        base_dir,
        raw_account_id,
        cleaned_row,
        overwrite_existing=overwrite_existing,
    )

    return {
        "account_id": raw_account_id,
        "clean_id": clean_id,
        "profile_dir": profile_dir,
        "profile_files_restored": profile_restored_cnt,
        "has_portable_session": preview["has_portable_session"],
        "cookie_count": preview["cookie_count"],
        "origin_count": preview["origin_count"],
        "dpapi_removed_count": len(removed_dpapi),
        "rebind_scheduled": rebind_scheduled,
        "warmup_scheduled": warmup_scheduled,
        "excel_upsert_status": excel_upsert_status,
        "passcode_restored": passcode_restored,
        "skipped_existing_items": skipped_existing_items,
    }
