"""
Excel設定ファイル管理 (openpyxl)
- Windows環境での PermissionError (Excelが開かれている場合) 対策
  -> 一時ファイルへのコピー読み取り & 再試行リトライ機構
- 「アカウント情報.xlsx」と「アカウント名情報.xlsx」の読み書き
"""

import os
import sys
import re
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


_FULLWIDTH_TRANS = str.maketrans("０１２３４５６７８９：；〜～−‐—－、／", "0123456789:;------,/")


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
                    base_dir = os.path.normpath(env_dir) if (env_dir and os.path.isdir(env_dir)) else (os.path.dirname(d) if os.path.basename(d) == "_app" else d)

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
        アカウント名.xlsx (例: wqwq1320.xlsx) の「動作設定」シートから
        全体設定および各アクション（リプライ、引用RT、いいね、DM、フォロー、AI生成）ごとの
        モード(,区切り複数可)・実行間隔最短/最長(秒)・連続処理件数最小/最大数を読込。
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
            "ai_engine": "gemini",
            "ai_model": "",
            "ai_fallback_models": "",
            "ai_dedicated_window": True,
            "ai_api_key": "",
            "ai_prompt": "",
            "block_media": True,
            "dm_passcode": "",
            "active_hours": "",
            "actions": {
                "dm": {"enabled": True, "mode": "検索最新,URLリスト（リプライ）,URLリスト（フォロー）", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 3, "max_batch": 8, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "like": {"enabled": False, "mode": "検索最新,HOMEおすすめ", "min_interval": 30.0, "max_interval": 90.0, "min_batch": 5, "max_batch": 10, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "follow": {"enabled": False, "mode": "検索最新,URLリスト（フォロー）", "min_interval": 60.0, "max_interval": 180.0, "min_batch": 3, "max_batch": 7, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "reply": {"enabled": False, "mode": "検索最新,URLリスト（リプライ）", "min_interval": 180.0, "max_interval": 600.0, "min_batch": 2, "max_batch": 5, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "quote": {"enabled": False, "mode": "話題の検索,トレンド", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 1, "max_batch": 3, "ai_gen": False, "like_enabled": False, "follow_enabled": False},
                "reply_ai": {"enabled": False, "mode": "検索最新,HOMEおすすめ,トレンド", "min_interval": 180.0, "max_interval": 600.0, "min_batch": 2, "max_batch": 5, "ai_gen": True, "like_enabled": False, "follow_enabled": False},
                "quote_ai": {"enabled": False, "mode": "ニュース,トレンド", "min_interval": 300.0, "max_interval": 900.0, "min_batch": 1, "max_batch": 3, "ai_gen": True, "like_enabled": False, "follow_enabled": False},
            },
            "auto_delete": _default_auto_delete_settings(),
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
                elif any(m in kc for m in ["aiフォールバック", "フォールバック", "予備ai", "予備モデル", "切替ai", "aifallback", "fallback"]):
                    res["ai_fallback_models"] = str(v).strip()
                elif "メディア" in kc:
                    res["block_media"] = str(v).strip().lower() not in ["0", "false", "off", "無効"]
                elif any(m in kc for m in ["稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours", "activehour"]):
                    res["active_hours"] = str(v).strip()
                s_on = str(v).strip().lower() in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                if "命令実行dm" in kc or kc == "dm": res["actions"]["dm"]["enabled"] = s_on
                elif "命令実行いいね" in kc or kc == "いいね": res["actions"]["like"]["enabled"] = s_on
                elif "命令実行フォロー" in kc or kc == "フォロー": res["actions"]["follow"]["enabled"] = s_on
                elif "命令実行リプライ" in kc: res["actions"]["reply"]["enabled"] = s_on
                elif "命令実行引用" in kc: res["actions"]["quote"]["enabled"] = s_on
                elif "リプライai生成" in kc: res["actions"]["reply_ai"]["enabled"] = s_on
                elif "引用リツイートai生成" in kc: res["actions"]["quote_ai"]["enabled"] = s_on

        # 2. アカウント専用Excel (例: wqwq1320.xlsx) の「動作設定」シートから優先読込
        found_auto_delete_section = False
        if target_path and os.path.exists(target_path):
            try:
                wb = self._safe_load_workbook(target_path, read_only=True)
                op_sheet = None
                for sname in ["動作設定", "設定", "アクション設定", "基本設定"]:
                    if sname in wb.sheetnames:
                        op_sheet = wb[sname]
                        break
                if op_sheet:
                    rows = list(op_sheet.iter_rows(values_only=True))
                    col_map = None
                    auto_del_col_map = None
                    for r in rows:
                        if not r or not any(r): continue
                        col0 = str(r[0] or "").strip()
                        col0_clean = col0.replace(" ", "").replace("　", "").replace("_", "").lower()

                        if "自動削除" in col0 or "自動解除" in col0:
                            found_auto_delete_section = True

                        # 注記・セクション見出し行はアクション誤認を防ぐためスキップ
                        if col0.startswith("※") or col0.startswith("【"):
                            continue

                        # 自動削除表のヘッダー行を検出して列インデックスを動的マッピング
                        if col0_clean in ["自動削除アクション", "自動削除", "削除アクション", "自動解除アクション", "autodelete", "autodeleteaction"]:
                            found_auto_delete_section = True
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

                        # アクション表のヘッダー行を検出して列インデックスを動的マッピング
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
                            if any(m in col0_clean for m in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "dmpin", "dmpasscode", "passcode"]):
                                res["dm_passcode"] = val1[:-2] if val1.endswith(".0") and val1[:-2].isdigit() else val1
                            elif "対象取得モード" in col0_clean:
                                res["target_mode"] = val1
                            elif "ランダムインターバル最小" in col0_clean:
                                try: res["target_min_sec"] = float(val1)
                                except: pass
                            elif "ランダムインターバル最大" in col0_clean:
                                try: res["target_max_sec"] = float(val1)
                                except: pass
                            elif "取得スクロール回数上限" in col0_clean:
                                try: res["scroll_limit"] = int(float(val1))
                                except: pass
                            elif "ターゲット件数" in col0_clean:
                                try: res["target_count"] = int(float(val1))
                                except: pass
                            elif "ホップ上限" in col0_clean or "parenthop" in col0_clean:
                                try: res["reply_parent_hop_limit"] = max(0, int(float(val1)))
                                except: pass
                            elif "url巡回上限" in col0_clean or "巡回上限" in col0_clean or "urllooplimit" in col0_clean:
                                try: res["reply_url_loop_limit"] = max(0, int(float(val1)))
                                except: pass
                            elif "aiエンジン" in col0_clean:
                                res["ai_engine"] = val1
                            elif "aiモデル" in col0_clean or col0_clean in ["モデル", "モデル名", "aimodel", "model"]:
                                res["ai_model"] = val1
                            elif any(m in col0_clean for m in ["aiフォールバック", "フォールバック", "予備ai", "予備モデル", "切替ai", "aifallback", "fallback"]):
                                res["ai_fallback_models"] = val1
                            elif "ai専用ウィンドウ" in col0_clean:
                                res["ai_dedicated_window"] = val1.lower() not in ["0", "false", "off", "無効"]
                            elif "aiapiキー" in col0_clean or "接続url" in col0_clean:
                                res["ai_api_key"] = val1
                            elif "aiプロンプト" in col0_clean:
                                res["ai_prompt"] = val1
                            elif "メディア読込ブロック" in col0_clean:
                                res["block_media"] = val1.lower() not in ["0", "false", "off", "無効"]
                            elif any(m in col0_clean for m in ["稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours", "activehour"]):
                                res["active_hours"] = val1

                        def _parse_row_cell(idx, def_val):
                            if idx is not None and len(r) > idx and r[idx] is not None and str(r[idx]).strip() != "":
                                return str(r[idx]).strip()
                            return def_val

                        if is_auto_delete_row and len(r) >= 3:
                            found_auto_delete_section = True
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
                                d_cfg = res["auto_delete"][del_key]
                                if auto_del_col_map is not None:
                                    idx_en = auto_del_col_map.get("enabled", 2)
                                    idx_min = auto_del_col_map.get("min_delay", 3)
                                    idx_max = auto_del_col_map.get("max_delay", 4)
                                    idx_max_run = auto_del_col_map.get("max_per_run", 5)
                                    idx_unit = auto_del_col_map.get("unit", 6)
                                else:
                                    idx_en, idx_min, idx_max, idx_max_run, idx_unit = 2, 3, 4, 5, 6

                                flag_str = _parse_row_cell(idx_en, "0").lower()
                                d_cfg["enabled"] = flag_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]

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
                                # ヘッダー未検出時：新11列フォーマット / 旧9列・旧8列フォーマットを自動判別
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
                                    res["actions"][act_key]["mode"] = m_val
                            elif res["target_mode"]:
                                res["actions"][act_key]["mode"] = res["target_mode"]

                            flag_str = _parse_row_cell(idx_en, "1" if res["actions"][act_key]["enabled"] else "0").lower()
                            res["actions"][act_key]["enabled"] = flag_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                            
                            try: res["actions"][act_key]["min_interval"] = float(_parse_row_cell(idx_min_i, res["actions"][act_key]["min_interval"]))
                            except: pass
                            try: res["actions"][act_key]["max_interval"] = float(_parse_row_cell(idx_max_i, res["actions"][act_key]["max_interval"]))
                            except: pass
                            try: res["actions"][act_key]["min_batch"] = int(float(_parse_row_cell(idx_min_b, res["actions"][act_key]["min_batch"])))
                            except: pass
                            try: res["actions"][act_key]["max_batch"] = int(float(_parse_row_cell(idx_max_b, res["actions"][act_key]["max_batch"])))
                            except: pass
                            ai_str = _parse_row_cell(idx_ai, "1" if res["actions"][act_key]["ai_gen"] else "0").lower()
                            res["actions"][act_key]["ai_gen"] = ai_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                            like_str = _parse_row_cell(idx_like, "1" if res["actions"][act_key].get("like_enabled") else "0").lower()
                            res["actions"][act_key]["like_enabled"] = like_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                            follow_str = _parse_row_cell(idx_follow, "1" if res["actions"][act_key].get("follow_enabled") else "0").lower()
                            res["actions"][act_key]["follow_enabled"] = follow_str in ["1", "1.0", "true", "yes", "on", "実行", "有効", "○", "〇", "o"]
                wb.close()
            except Exception:
                pass

            if not found_auto_delete_section:
                try:
                    self.ensure_auto_delete_section(target_path)
                except Exception:
                    pass

        return res

    def ensure_auto_delete_section(self, target_path: str) -> bool:
        """
        既存の「<アカウント名>.xlsx」の「動作設定」シートに
        【実行後の自動削除・解除設定】セクションが無い場合のみ、初期値(すべてOFF=0)で自動追記する。
        Excel編集中(PermissionError)の場合は安全にスキップする。
        """
        if not target_path or not os.path.exists(target_path):
            return False
        try:
            from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

            wb = openpyxl.load_workbook(target_path)
            op_sheet = None
            for sname in ["動作設定", "設定", "アクション設定", "基本設定"]:
                if sname in wb.sheetnames:
                    op_sheet = wb[sname]
                    break
            if op_sheet is None:
                wb.close()
                return False

            for r_idx in range(1, op_sheet.max_row + 1):
                c0 = str(op_sheet.cell(row=r_idx, column=1).value or "").strip()
                if "自動削除" in c0 or "自動解除" in c0 or "フォロー解除" in c0:
                    wb.close()
                    return False

            last_row = 0
            for r_idx in range(1, op_sheet.max_row + 1):
                if any(op_sheet.cell(row=r_idx, column=c_idx).value not in (None, "") for c_idx in range(1, 12)):
                    last_row = r_idx

            spacer_row = last_row + 1
            sec_row = spacer_row + 1
            hdr_row = sec_row + 1
            data_start = hdr_row + 1

            thin = Side(style="thin", color="94A3B8")
            border_std = Border(top=thin, left=thin, bottom=thin, right=thin)
            rose_side = Side(style="thin", color="9F1239")
            border_sec = Border(top=rose_side, left=rose_side, bottom=rose_side, right=rose_side)
            note_side = Side(style="thin", color="FDA4AF")
            border_note = Border(top=note_side, left=note_side, bottom=note_side, right=note_side)

            op_sheet.row_dimensions[spacer_row].height = 12
            op_sheet.row_dimensions[sec_row].height = 26
            op_sheet.cell(row=sec_row, column=1, value="【実行後の自動削除・解除設定（指定ランダム時間経過後に自動実行）】")
            for c_idx in range(1, 12):
                cell = op_sheet.cell(row=sec_row, column=c_idx)
                cell.fill = PatternFill(start_color="9F1239", end_color="9F1239", fill_type="solid")
                cell.font = Font(name="Meiryo UI", size=11, bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.border = border_sec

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
            op_sheet.row_dimensions[hdr_row].height = 28
            for c_idx, (h_lbl, h_fill, _, h_align, _) in enumerate(headers, start=1):
                cell = op_sheet.cell(row=hdr_row, column=c_idx, value=h_lbl)
                cell.fill = PatternFill(start_color=h_fill, end_color=h_fill, fill_type="solid")
                cell.font = Font(name="Meiryo UI", size=10, bold=True, color="FFFFFF")
                cell.alignment = Alignment(horizontal=h_align, vertical="center", wrap_text=True)
                cell.border = border_std

            matrix = [
                ["自動削除 フォロー解除", "ツールでフォローした相手を指定ランダム時間後に自動フォロー解除", 0, 60, 180, 10, "分", "ツール実行分のみ対象", "", "", "既存フォローは解除せずツール履歴(follow)のみ解除（1=ON / 0=OFF）"],
                ["自動削除 いいね解除", "ツールでいいねした投稿を指定ランダム時間後に自動いいね解除", 0, 60, 180, 10, "分", "ツール実行分のみ対象", "", "", "連動いいね・単体いいね両方を対象に指定時間後に取り消し"],
                ["自動削除 リプライ削除", "ツールが送信した自分のリプライを指定ランダム時間後に自動削除", 0, 120, 360, 10, "分", "自分の送信リプライのみ", "", "", "AI生成リプライ・定型リプライ両方の自ポストのみを削除（重複防止DBは維持）"],
                ["自動削除 引用リツイート削除", "ツールが投稿した自分の引用RTを指定ランダム時間後に自動削除", 0, 120, 360, 10, "分", "自分の投稿引用RTのみ", "", "", "AI生成引用RT・定型引用RT両方の自ポストのみを削除（重複防止DBは維持）"],
            ]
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

            wb.save(target_path)
            wb.close()
            return True
        except PermissionError:
            return False
        except Exception:
            return False

    def _extract_sheet_messages(self, sheet) -> list[str]:
        """シートから登録文章（全文）を確実に抽出。列順（タイトル先頭等）や空行に柔軟対応"""
        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            return []
        
        # 1行目がヘッダーか判定
        header_row = [str(c or "").strip().lower() for c in rows[0]]
        content_keywords = ["dm内容", "本文", "メッセージ", "内容", "文章", "テキスト", "content", "message", "text", "送信文"]
        title_keywords = ["タイトル", "title", "件名", "見出し", "概要", "区分", "カテゴリ", "category", "id", "no", "番号", "項目"]
        
        target_col = None
        # ヘッダーから本文列を特定
        for col_idx, h in enumerate(header_row):
            h_clean = h.replace(" ", "").replace("　", "").replace("_", "")
            if any(k in h_clean for k in content_keywords) and not any(tk in h_clean for tk in title_keywords):
                target_col = col_idx
                break
        
        data_rows = rows[1:] if any(any(k in h for k in content_keywords + title_keywords) for h in header_row) else rows
        
        if target_col is None:
            # ヘッダーが見当たらない場合、各列の平均文字列長を比較して本文列（一番文章が長い列）を判定
            best_col = 0
            max_len = -1
            if data_rows:
                num_cols = max((len(r) for r in data_rows if r), default=1)
                for c in range(num_cols):
                    col_texts = [str(r[c]).strip() for r in data_rows if r and len(r) > c and r[c] is not None]
                    avg_len = sum(len(t) for t in col_texts) / (len(col_texts) or 1)
                    if avg_len > max_len:
                        max_len = avg_len
                        best_col = c
            target_col = best_col

        templates = []
        for row in data_rows:
            if not row or len(row) <= target_col:
                continue
            val = row[target_col]
            if val is not None:
                s = str(val).strip()
                # ヘッダー文字列そのものの混入を除外
                if s and s.lower() not in content_keywords and s.lower() not in title_keywords:
                    templates.append(s)
        return templates

    def load_dm_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「DM内容」シートから送信テキスト一覧を読込（文章全体の完全抽出対応）"""
        templates = []
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                for sname in ["DM内容", "dm内容", "DM", "dm", "メッセージ内容", "DM文面"]:
                    if sname in wb.sheetnames:
                        sheet = wb[sname]
                        extracted = self._extract_sheet_messages(sheet)
                        if extracted:
                            templates.extend(extracted)
                            break
                wb.close()
                if templates:
                    break
        return templates

    def load_reply_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「リプライ内容」シートから送信テキスト一覧を読込"""
        templates = []
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                for sname in ["リプライ内容", "リプライ文面", "リプライ"]:
                    if sname in wb.sheetnames:
                        sheet = wb[sname]
                        extracted = self._extract_sheet_messages(sheet)
                        if extracted:
                            templates.extend(extracted)
                            break
                wb.close()
                if templates:
                    break
        return templates

    def load_quote_templates(self, target_path_override: str = None) -> list[str]:
        """「アカウント名.xlsx」の「引用リツイート内容」シートから送信テキスト一覧を読込"""
        templates = []
        target_file = target_path_override or self.target_list_path
        paths = [p for p in [target_file, self.target_list_path, self.account_config_path] if p]
        seen_paths = set()
        for path in paths:
            if path in seen_paths:
                continue
            seen_paths.add(path)
            if os.path.exists(path):
                wb = self._safe_load_workbook(path, read_only=True)
                for sname in ["引用リツイート内容", "引用RT内容", "引用リツイート"]:
                    if sname in wb.sheetnames:
                        sheet = wb[sname]
                        extracted = self._extract_sheet_messages(sheet)
                        if extracted:
                            templates.extend(extracted)
                            break
                wb.close()
                if templates:
                    break
        return templates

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

    def load_search_keywords(self, target_path_override: str = None, action_type: str = "") -> list[dict]:
        """「アカウント名.xlsx」の「検索_{DM/リプライ/引用RT}」（または旧「検索キーワード_*」「検索キーワード」）シートからキーワード一覧を読込"""
        keywords = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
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
        """「アカウント名.xlsx」の「リプURL_{DM/リプライ/引用RT}」（または旧「URLリスト_リプライ_*」「URLリスト_リプライ」）シートからリプライURL一覧を読込"""
        urls = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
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
        """「アカウント名.xlsx」の「フォローURL_{DM/リプライ/引用RT}」（または旧「URLリスト_フォロー_*」「URLリスト_フォロー」）シートからフォローURL一覧を読込"""
        urls = []
        _, suffixes = self._resolve_action_sheet_suffixes(action_type)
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
        00導入文 / 01あなたの役割 / 02キャラ設定 / 03目的 / 04具体的なCTA（行動喚起） / 05アカウント知識DB / 06口調・文体ルール /
        07対象の投稿情報（複数パターン・複数行対応） / 08分析・文章作成指示 / 09作成方針（自動選定） / 10NGルール / 11出力ルール を読込。
        空欄または「OFF」「なし」「無効」で各項目を無効化可能。旧構成・固定表記も自動互換対応。
        """
        act_low = str(action_type or "").lower()
        is_dm = "dm" in act_low
        is_quote = (not is_dm) and ("quote" in act_low)
        if is_dm:
            default_cfg = {
                "intro": "以下の対象者・投稿情報に対して、魅力的な{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上の投稿やプロフィール文脈を理解したうえで、相手に寄り添った自然なダイレクトメッセージ（DM）を作成する担当者です。",
                "purpose": (
                    "・投稿内容やプロフィールを踏まえて個別に寄り添い、「丁寧に見てくれている誠実な担当者」という安心感を持ってもらうこと\n"
                    "・いきなり条件を押し付けず、仕事探しや相談が必要なときに気軽に返信してもらえる関係を作ること"
                ),
                "cta": (
                    "・相手の状況や投稿内容に求人・働き方への関心が見られる場合は、「もし気になる点や条件面で知りたいことがあれば、いつでもこのままご返信ください」と柔らかい返答のきっかけを添えてください。\n"
                    "・求人に関係のない日常投稿や初対面の相手には無理に勧誘・CTAを入れず、まずは挨拶と自然な共感で信頼感を優先してください。"
                ),
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、警戒心を与えない丁寧な会話を心がけてください。"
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
                    "・投稿者: @{投稿者}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・プロフィール: {プロフィール情報}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\""
                ),
                "instruction": (
                    "対象者の投稿内容・プロフィール・文脈・感情を分析したうえで、初対面のDMとして自然で返信しやすい個別メッセージを1つ作成してください。\n"
                    "・冒頭では相手の投稿内容や雰囲気に一言自然に寄り添い、テンプレート感や一斉送信感をなくしてください。\n"
                    "・当店の求人に関連する悩みや関心がある場合は、具体的なCTAに沿って店舗直接募集の特徴や質問しやすい窓口をさりげなく伝えてください。\n"
                    "・求人に関係のない内容であれば、無理に募集の話を入れず挨拶と共感中心の温かいメッセージにしてください。\n"
                    "・仲介・紹介業者のような表現は使用せず、実際の店舗採用担当者として対応してください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・CTA・キャラ・知識DB（相手と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感中心・丁寧な補足・質問しやすい案内など）検討し、"
                    "対象者に最も自然で警戒されにくい1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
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
                "fixed_text_mode": "off",
                "fixed_texts": [],
                "has_sheet": False,
            }
        elif is_quote:
            default_cfg = {
                "intro": "以下の投稿を引用し、フォロワーや閲覧者にとって価値のある{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上で他者の投稿を引用し、自身のフォロワーや仕事探し中の閲覧者に向けて有益な視点・感想・補足を届ける発信担当者です。",
                "purpose": (
                    "・引用元の話題や現場の声に対して実体験や店舗目線の補足を添え、「現場を分かっている誠実な店舗」という信頼感を持ってもらうこと\n"
                    "・タイムライン経由で投稿を見た求職者やフォロワーが、安心してプロフィール確認やDM相談へ進めるきっかけを作ること"
                ),
                "cta": (
                    "・引用元の話題が働き方や条件・業界事情に関わる場合は、タイムラインの閲覧者に向けて「気になる点や条件の詳細はプロフィールやDMから気軽にどうぞ」と自然に案内してください。\n"
                    "・雑談や一般的な共感ネタの場合は無理に募集案内を入れず、フォローやプロフィール閲覧につながる共感・気づきを残してください。"
                ),
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、安心感のある発信を心がけてください。"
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
                    "・投稿者: @{投稿者}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\""
                ),
                "instruction": (
                    "引用元の投稿内容・主張・背景を分析したうえで、自分のフォロワーや閲覧者にも価値が伝わる引用リツイートコメントを1つ作成してください。\n"
                    "・元投稿を単に言い換えるだけでなく、店舗側の視点・共感・補足・現場感のいずれかを1つ添えてください。\n"
                    "・求人・働き方に関連する話題であれば、具体的なCTAに沿って店舗直接募集の特徴や相談窓口を自然に伝えてください。\n"
                    "・求人に関係のない話題では無理に宣伝を絡めず、元投稿への敬意ある感想・共感のみにしてください。\n"
                    "・元投稿者への直接の挨拶（「リプ失礼します」等）ではなく、タイムライン向けの引用コメントとして書いてください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・CTA・キャラ・知識DB（投稿と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感・補足・店舗視点の共有など）検討し、"
                    "引用元の投稿に最も自然で価値のある1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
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
                "fixed_text_mode": "off",
                "fixed_texts": [],
                "has_sheet": False,
            }
        else:
            default_cfg = {
                "intro": "以下の投稿に対して、魅力的な{アクション}のメッセージを作成してください。",
                "role": "あなたはX(Twitter)上の投稿内容を理解したうえで、相手に寄り添った自然なコミュニケーションを行う担当者です。",
                "purpose": (
                    "・投稿者の気持ちや現場感に共感し、「誠実で話しかけやすい採用担当者」という安心感を持ってもらうこと\n"
                    "・強い営業や勧誘をせず、仕事探しや相談が必要なときにプロフィールやDMで気軽に声をかけてもらえる関係を作ること"
                ),
                "cta": (
                    "・投稿内容に共感しつつ、仕事探しや環境選びに関心がありそうな場合は、プロフィール記載の募集情報を見てもらうか、気になる点があればDMで気軽に質問してもらえる流れを作ってください。\n"
                    "・求人に関係のない日常投稿では無理にCTAを入れず、まずは会話の親近感と信頼感を優先してください。"
                ),
                "character": (
                    "あなたは大阪・信太山新地にある店舗の直接採用担当者です。\n"
                    "求人仲介業者・紹介業者・斡旋業者ではなく、実際に募集している店舗側の人間として対応します。\n"
                    "店舗の採用担当者として、誠実で親しみやすく、安心感のある会話を心がけてください。"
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
                    "・投稿者: @{投稿者}\n"
                    "・投稿URL: {投稿URL}\n"
                    "・投稿本文:\n"
                    "\"\"\"\n"
                    "{投稿本文}\n"
                    "\"\"\""
                ),
                "instruction": (
                    "リプライ元の投稿内容・文脈・感情を分析したうえで、話題に自然に噛み合う返信を1つ作成してください。\n"
                    "・当店の求人に関連する話題であれば、店舗で直接募集していることや、時期・仕事内容・待遇について質問できることを自然に伝えてください。\n"
                    "・求人に関係のない投稿には無理に求人の話をしないでください。\n"
                    "・相手が仕事探しに興味を持っている場合は、具体的なCTAに沿ってプロフィール確認やDM相談をさりげなく案内してください。\n"
                    "・仲介・紹介業者のような表現は使用せず、実際の店舗採用担当者として対応してください。"
                ),
                "examples": "",
                "selection_rule": (
                    "設定された役割・目的・CTA・キャラ・知識DB（投稿と関係ある要素のみ）・指示に沿った切り口を内部で3パターン（共感・補足・視点の共有など）検討し、"
                    "対象の投稿に最も自然で噛み合っている1つだけを選んでください。\n"
                    "※検討過程や他案・比較・番号（1. 2. 3. 等）は一切書かず、選んだ1つの{アクション}本文のみを出力してください。"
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
        elif is_quote:
            dedicated_names = [
                "aiプロンプト引用リツイート", "aiプロンプト引用rt", "aiプロンプト引用",
                "aiプロンプト(引用リツイート)", "aiプロンプト(引用rt)", "aiプロンプト(引用)",
                "引用リツイートaiプロンプト", "引用rtプロンプト", "引用プロンプト",
            ]
        else:
            dedicated_names = [
                "aiプロンプトリプライ", "aiプロンプト(リプライ)", "aiプロンプト返信",
                "aiプロンプト(返信)", "リプライaiプロンプト", "リプライプロンプト",
            ]
        legacy_names = ["aiプロンプト", "aiプロンプト設定", "プロンプトai"]

        for path in paths:
            if path in seen_paths or not os.path.exists(path):
                continue
            seen_paths.add(path)
            try:
                wb = self._safe_load_workbook(path, read_only=True)
                ai_sheet = None
                legacy_sheet = None
                for sname in wb.sheetnames:
                    sc = (
                        sname.replace(" ", "")
                        .replace("　", "")
                        .replace("_", "")
                        .replace("（", "(")
                        .replace("）", ")")
                        .lower()
                    )
                    if sc in dedicated_names:
                        ai_sheet = wb[sname]
                        break
                    if sc in legacy_names and legacy_sheet is None:
                        legacy_sheet = wb[sname]
                if ai_sheet is None:
                    ai_sheet = legacy_sheet
                if ai_sheet is not None:
                    res = {
                        "intro": "__AUTO__",
                        "role": "",
                        "purpose": "",
                        "cta": "",
                        "character": "",
                        "knowledge_db": "",
                        "tone_style": "",
                        "post_format": "__AUTO__",
                        "instruction": "",
                        "examples": "",
                        "selection_rule": "__AUTO__",
                        "ng_rules": "",
                        "output_rule": "",
                        "fixed_text_mode": "off",
                        "fixed_texts": [],
                        "has_sheet": True,
                    }

                    def _norm_fixed_mode(v: str) -> str:
                        sv = (v or "").strip().lower()
                        if not sv or sv in ("off", "none", "false", "0", "なし", "無効", "不要", "使わない", "挿入しない"):
                            return "off"
                        if any(t in sv for t in ("ランダム", "乱数", "抽選", "random", "rand")):
                            return "random"
                        if any(t in sv for t in ("順番", "順", "ローテ", "sequential", "order", "on", "1", "true", "有効", "する")):
                            return "sequential"
                        return "off"

                    saw_post_row = False
                    post_format_parts = []
                    rows = list(ai_sheet.iter_rows(values_only=True))
                    for row in rows:
                        if not row:
                            continue
                        k_raw = str(row[0] or "").strip()
                        if not k_raw:
                            continue
                        k_clean = k_raw.replace(" ", "").replace("　", "").replace("_", "").lower()
                        if k_clean in ["項目", "設定項目", "キー", "key", "item"]:
                            continue
                        val = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ""
                        is_legacy_auto = val.startswith(("（実行時に自動挿入", "(実行時に自動挿入"))
                        if any(m in k_clean for m in ["固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入", "fixedtextmode"]):
                            res["fixed_text_mode"] = _norm_fixed_mode(val)
                        elif any(m in k_clean for m in ["固定文章", "固定文", "末尾固定", "追加固定", "fixedtext"]):
                            norm_ft = _norm_prompt_cell(val)
                            if norm_ft:
                                res["fixed_texts"].append(norm_ft)
                        elif any(m in k_clean for m in ["導入文", "冒頭文", "基本依頼文", "依頼文", "導入", "intro"]):
                            res["intro"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["あなたの役割", "役割", "タスク宣言", "role"]):
                            res["role"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["具体的なcta", "cta", "行動喚起"]):
                            res["cta"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["dmの目的", "ダイレクトメッセージの目的", "メッセージの目的", "引用リツイートの目的", "引用の目的", "リプライの目的", "返信の目的", "投稿の目的", "目的", "ゴール", "purpose", "goal"]):
                            res["purpose"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["アカウント知識", "知識db", "知識ベース", "知識データ", "店舗の前提知識", "前提知識", "参照情報", "背景知識", "ナレッジ", "店舗情報", "knowledgedb", "knowledge"]):
                            res["knowledge_db"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["キャラ", "立場", "前提", "冒頭", "persona", "character"]):
                            res["character"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["口調", "文体", "トーン", "語り口", "一人称", "絵文字", "tonestyle", "tone"]):
                            res["tone_style"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["作成方針", "自動選定", "選定方針", "selectionrule"]):
                            res["selection_rule"] = "__AUTO__" if is_legacy_auto else _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["お手本", "サンプル", "返信例", "例文", "fewshot", "example", "sample"]):
                            res["examples"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["ngルール", "ng表現", "禁止ワード", "禁止表現", "避ける", "ngrule", "ng"]):
                            res["ng_rules"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["取得url", "対象の投稿情報", "投稿情報", "ポスト情報", "ツイート情報", "投稿フォーマット", "urlフォーマット", "postformat"]):
                            saw_post_row = True
                            if is_legacy_auto:
                                post_format_parts.append("__AUTO__")
                            else:
                                norm_pf = _norm_prompt_cell(val)
                                if norm_pf:
                                    post_format_parts.append(norm_pf)
                        elif any(m in k_clean for m in ["出力ルール", "出力形式", "禁止", "末尾", "outputrule", "output"]):
                            res["output_rule"] = _norm_prompt_cell(val)
                        elif any(m in k_clean for m in ["dm元の分析", "dm作成指示", "リプライ元の分析", "引用元の分析", "分析・文章作成指示", "分析指示", "文章作成指示", "プロンプト", "指示", "instruction", "prompt"]):
                            res["instruction"] = _norm_prompt_cell(val)
                    if saw_post_row:
                        non_auto_parts = [p for p in post_format_parts if p != "__AUTO__"]
                        if non_auto_parts:
                            res["post_format"] = "\n---\n".join(non_auto_parts)
                        elif "__AUTO__" in post_format_parts:
                            res["post_format"] = "__AUTO__"
                        else:
                            res["post_format"] = ""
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
                    sheet.append(new_row)
                    wb.save(target_file)

                wb.close()
                return
            except PermissionError:
                time.sleep(1.0)
            except Exception as e:
                print(f"⚠️ 新規ターゲット追記エラー: {e}")
                break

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

    if fname_low in _MIGRATION_LOCK_FILE_NAMES or fname_low == ".portable_needs_rebind":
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
        if changed > 0:
            wb.save(excel_path)
        wb.close()
    except Exception:
        pass
    return changed


def export_account_package(base_dir: str, account_id: str, dest_zip_path: str, account_row: dict = None) -> dict:
    """
    1アカウント分のプロファイル（portable_session.json含む・キャッシュ/ロック除外）と
    関連データ（アカウント設定行・個別Excel・DB・画像フォルダ・DMパスコード）を .zip に書き出す。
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
    data_files_manifest = []
    skipped_files = []
    asset_dirs_manifest = []
    from_shared_template = False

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

            # 2. data/excel/
            excel_path, is_shared_tmpl = _find_dedicated_excel_for_account(base_dir, raw_account_id)
            from_shared_template = is_shared_tmpl
            if excel_path and os.path.isfile(excel_path):
                excel_arc_name = f"{clean_id}.xlsx" if is_shared_tmpl else os.path.basename(excel_path)
                arc_path = f"data/excel/{excel_arc_name}"
                try:
                    zf.write(excel_path, arc_path)
                    data_files_manifest.append(f"excel/{excel_arc_name}")
                except (PermissionError, FileNotFoundError, OSError) as err:
                    skipped_files.append(f"{arc_path} ({err.__class__.__name__})")

            # 3. data/db/
            db_path = _find_account_db_file(base_dir, raw_account_id)
            if db_path and os.path.isfile(db_path):
                db_arc = f"data/db/{os.path.basename(db_path)}"
                try:
                    zf.write(db_path, db_arc)
                    data_files_manifest.append(f"db/{os.path.basename(db_path)}")
                except (PermissionError, FileNotFoundError, OSError) as err:
                    skipped_files.append(f"{db_arc} ({err.__class__.__name__})")

            # 4. data/assets/ (アカウント専用画像フォルダ等があれば同梱)
            for abs_asset_dir, rel_asset_dir in _find_account_asset_dirs(base_dir, raw_account_id):
                asset_dirs_manifest.append(rel_asset_dir)
                for w_root, _, a_files in os.walk(abs_asset_dir):
                    for af in sorted(a_files):
                        if af.startswith("~$") or af.lower().endswith(".tmp"):
                            continue
                        abs_af = os.path.join(w_root, af)
                        rel_sub = os.path.relpath(abs_af, base_dir).replace("\\", "/")
                        arc_af = f"data/assets/{rel_sub}"
                        try:
                            zf.write(abs_af, arc_af)
                            data_files_manifest.append(f"assets/{rel_sub}")
                        except (PermissionError, FileNotFoundError, OSError) as err:
                            skipped_files.append(f"{arc_af} ({err.__class__.__name__})")

            # 5. account_manifest.json
            manifest = {
                "format_version": 1,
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
                "data_files": data_files_manifest,
                "asset_dirs": asset_dirs_manifest,
                "from_shared_template": from_shared_template,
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
        "data_files": data_files_manifest,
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

        # 全エントリに対して Zip Slip / 不正パス検証
        dummy_root = os.path.abspath(base_dir or tempfile.gettempdir())
        profile_entries = 0
        data_entries = 0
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
            elif norm.startswith("data/"):
                data_entries += 1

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
        "existing_excel": False,
        "existing_db": False,
        "existing_account_row": False,
    }
    if base_dir and os.path.isdir(base_dir):
        conflicts["existing_profile"] = os.path.isdir(os.path.join(base_dir, "browser_profiles", clean_id))
        ex_path, ex_shared = _find_dedicated_excel_for_account(base_dir, clean_id)
        conflicts["existing_excel"] = bool(ex_path and not ex_shared and os.path.isfile(ex_path))
        conflicts["existing_db"] = bool(_find_account_db_file(base_dir, clean_id))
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
        "format_version": manifest.get("format_version", 1),
        "account_id": str(manifest.get("account_id") or clean_id),
        "clean_id": clean_id,
        "exported_at": str(manifest.get("exported_at") or ""),
        "source_hostname": str((manifest.get("host_fingerprint") or {}).get("hostname") or ""),
        "has_portable_session": has_portable,
        "cookie_count": cookie_count,
        "origin_count": origin_count,
        "profile_entries": profile_entries,
        "data_entries": data_entries,
        "data_files": list(manifest.get("data_files") or []),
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
    アカウント書き出し .zip を検証・展開し、以下を安全に復元する：
      - Zip Slip 完全防止
      - browser_profiles/<id>/ 復元（旧DPAPI Cookies* とロックファイルをスキップ/除去し .portable_needs_rebind を配置）
      - アカウント別 Excel / DB / 画像フォルダ復元（プロファイルパス等の環境補正付き）
      - アカウント情報.xlsx への Upsert（他アカウント行・既存列を保持）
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
    data_restored_files = []
    restored_excel_paths = []
    skipped_existing_items = []
    rebind_scheduled = False

    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            norm = str(info.filename or "").replace("\\", "/")
            if norm.endswith("/"):
                continue
            if norm == "account_manifest.json":
                continue

            # 1. profile/
            if norm.startswith("profile/"):
                rel_sub = norm[len("profile/"):]
                if not rel_sub:
                    continue
                rel_parts = tuple(p for p in rel_sub.split("/") if p)
                if _is_dpapi_cookie_relpath(rel_parts):
                    continue
                if any(p.lower() in _MIGRATION_LOCK_FILE_NAMES for p in rel_parts):
                    continue
                if rel_parts[-1].lower() == ".portable_needs_rebind":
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
                continue

            # 2. data/
            if norm.startswith("data/"):
                sub = norm[len("data/"):]
                if sub.startswith("excel/"):
                    fname = os.path.basename(sub[len("excel/"):])
                    if not fname or fname.startswith("~$"):
                        continue
                    if fname in ("アカウント情報.xlsx", "アカウント名.xlsx", "アカウント名情報.xlsx"):
                        fname = f"{clean_id}.xlsx"
                    dest_excel = _safe_zip_resolve(base_dir, fname, zip_info=info)
                    if not overwrite_existing and os.path.exists(dest_excel):
                        skipped_existing_items.append(norm)
                        continue
                    os.makedirs(os.path.dirname(dest_excel), exist_ok=True)
                    with zf.open(info, "r") as src, open(dest_excel, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    restored_excel_paths.append(dest_excel)
                    data_restored_files.append(fname)
                elif sub.startswith("db/"):
                    fname = os.path.basename(sub[len("db/"):])
                    if not fname:
                        continue
                    from db_manager import get_db_dir
                    db_dir = get_db_dir(base_dir)
                    dest_db = _safe_zip_resolve(db_dir, fname, zip_info=info)
                    if not overwrite_existing and os.path.exists(dest_db):
                        skipped_existing_items.append(norm)
                        continue
                    os.makedirs(os.path.dirname(dest_db), exist_ok=True)
                    with zf.open(info, "r") as src, open(dest_db, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    data_restored_files.append(f"db/{fname}")
                elif sub.startswith("assets/"):
                    rel_asset = sub[len("assets/"):]
                    if not rel_asset:
                        continue
                    dest_asset = _safe_zip_resolve(base_dir, rel_asset, zip_info=info)
                    if not overwrite_existing and os.path.exists(dest_asset):
                        skipped_existing_items.append(norm)
                        continue
                    os.makedirs(os.path.dirname(dest_asset), exist_ok=True)
                    with zf.open(info, "r") as src, open(dest_asset, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    data_restored_files.append(rel_asset)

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

    # 復元されたExcelファイル内の旧環境プロファイルパスを現環境向けに補正
    normalized_path_count = 0
    for ep in restored_excel_paths:
        normalized_path_count += _normalize_excel_paths_after_import(ep, base_dir, clean_id)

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
        "data_files_restored": data_restored_files,
        "has_portable_session": preview["has_portable_session"],
        "cookie_count": preview["cookie_count"],
        "origin_count": preview["origin_count"],
        "dpapi_removed_count": len(removed_dpapi),
        "rebind_scheduled": rebind_scheduled,
        "excel_upsert_status": excel_upsert_status,
        "passcode_restored": passcode_restored,
        "normalized_path_count": normalized_path_count,
        "skipped_existing_items": skipped_existing_items,
    }
