# -*- coding: utf-8 -*-
"""
X(Twitter) 自動DM・リプライ・送信ツール Pro
メイン実行エントリポイント
Windows環境 (デスクトップ配下 x_auto_dm_tool フォルダ) 想定
"""

import os
import sys
import re
import time
import random
import difflib
import hashlib
import unicodedata
import traceback
import threading
import concurrent.futures
from datetime import datetime, timedelta

# Windows CP932 / Emoji UnicodeEncodeError 対策 (標準入出力をUTF-8化)
if sys.platform == "win32":
    try:
        if sys.stdout is not None:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if sys.stderr is not None:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from config_manager import (
    ConfigManager,
    parse_active_hours_spec,
    is_within_active_hours,
    is_placeholder_target,
    normalize_target_filter_mode,
    normalize_media_block_mode,
    parse_ng_words_list,
)
from db_manager import (
    DatabaseManager,
    AccountHealthManager,
    get_db_dir,
    get_account_db_path,
    get_log_dir,
    get_account_log_path,
    AccountLogger,
    sanitize_filename,
    normalize_tweet_url,
    load_runtime_recovery_state,
    save_runtime_recovery_state,
    mark_runtime_clean_stop,
    write_watchdog_heartbeat,
)
from browser_controller import XBrowserController


def is_low_spec_mode_enabled() -> bool:
    return os.environ.get("TOOL_LOW_SPEC_MODE", "").strip().lower() in ("1", "true", "yes", "on")


def is_headless_mode_enabled() -> bool:
    return os.environ.get("TOOL_HEADLESS", "").strip().lower() in ("1", "true", "yes", "on")


def is_simultaneous_guard_enabled() -> bool:
    return os.environ.get("TOOL_SIMULTANEOUS_GUARD", "1").strip().lower() not in ("0", "false", "no", "off")


def is_stealth_env_guard_enabled() -> bool:
    return os.environ.get("TOOL_STEALTH_ENV_GUARD", "1").strip().lower() not in ("0", "false", "no", "off")


def get_startup_warmup_mode() -> str:
    val = os.environ.get("TOOL_STARTUP_WARMUP_MODE", "always").strip().lower()
    if val in ("0", "false", "no", "off", "無効"):
        return "off"
    if val in ("startup_only", "startup", "起動時のみ"):
        return "startup_only"
    if val in ("wait_only", "wait", "待機中のみ"):
        return "wait_only"
    if val in ("migration", "import", "rebind", "移行直後のみ"):
        return "migration"
    return "always"

def get_base_dir() -> str:
    """PyInstaller EXE化実行環境・python/ / _app/ 実行環境でルートディレクトリを取得"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
    if env_dir and os.path.isdir(env_dir):
        return os.path.normpath(env_dir)
    d = os.path.dirname(os.path.abspath(__file__))
    if os.path.basename(d) in ("_app", "python"):
        return os.path.dirname(d)
    return d

PAUSE_FILE = os.path.join(get_base_dir(), ".pause")
STOP_FILE = os.path.join(get_base_dir(), ".stop")

_ACTIVITY_LOCK = threading.Lock()
_ACTIVITY_STATE = {
    "ts": time.time(),
    "mode": "running",
    "stage": "startup",
}
_HEARTBEAT_THREAD_STARTED = False


def touch_runtime_activity(mode: str = "running", stage: str = ""):
    """処理進行・正常待機中の最新活動時刻を更新（ウォッチドッグのフリーズ誤検知防止）"""
    with _ACTIVITY_LOCK:
        _ACTIVITY_STATE["ts"] = time.time()
        if mode:
            _ACTIVITY_STATE["mode"] = str(mode)
        if stage:
            _ACTIVITY_STATE["stage"] = str(stage)[:80]


def _start_heartbeat_writer_thread(base_dir: str):
    global _HEARTBEAT_THREAD_STARTED
    if _HEARTBEAT_THREAD_STARTED:
        return
    _HEARTBEAT_THREAD_STARTED = True
    touch_runtime_activity("running", "startup")

    def _hb_loop():
        while True:
            try:
                with _ACTIVITY_LOCK:
                    snap_ts = float(_ACTIVITY_STATE.get("ts") or time.time())
                    snap_mode = str(_ACTIVITY_STATE.get("mode") or "running")
                    snap_stage = str(_ACTIVITY_STATE.get("stage") or "")
                write_watchdog_heartbeat(base_dir, snap_ts, mode=snap_mode, stage=snap_stage, pid=os.getpid())
            except Exception:
                pass
            time.sleep(3.0)

    t = threading.Thread(target=_hb_loop, name="WatchdogHeartbeatThread", daemon=True)
    t.start()


_WAIT_RESET_LOCK = threading.Lock()
_WAIT_RESET_STATE = {
    "wait_reset_at": 0.0,
    "delete_wait_reset_at": 0.0,
    "last_checked_ts": 0.0,
}


def sync_wait_reset_from_disk(base_dir: str, account_ready_times: dict = None, force: bool = False) -> float:
    """GUI側の「待機時間リセット」が実行されたかを監視し、検知時はメモリ上の待機時間も即クリア"""
    now = time.time()
    with _WAIT_RESET_LOCK:
        if (not force) and (now - _WAIT_RESET_STATE["last_checked_ts"] < 1.0):
            return _WAIT_RESET_STATE["wait_reset_at"]
        _WAIT_RESET_STATE["last_checked_ts"] = now

    try:
        rec = load_runtime_recovery_state(base_dir)
    except Exception:
        rec = {}
    if not isinstance(rec, dict):
        return _WAIT_RESET_STATE["wait_reset_at"]

    disk_wait_reset = float(rec.get("wait_reset_at") or 0.0)
    disk_del_reset = float(rec.get("delete_wait_reset_at") or 0.0)
    reset_triggered = False
    with _WAIT_RESET_LOCK:
        if disk_wait_reset > _WAIT_RESET_STATE["wait_reset_at"]:
            _WAIT_RESET_STATE["wait_reset_at"] = disk_wait_reset
            reset_triggered = True
        if disk_del_reset > _WAIT_RESET_STATE["delete_wait_reset_at"]:
            _WAIT_RESET_STATE["delete_wait_reset_at"] = disk_del_reset
        cur_reset_ts = _WAIT_RESET_STATE["wait_reset_at"]

    if reset_triggered and isinstance(account_ready_times, dict):
        for k in list(account_ready_times.keys()):
            if not str(k).startswith("__"):
                account_ready_times.pop(k, None)
        pw = account_ready_times.get("__pending_waits__")
        if isinstance(pw, dict):
            pw.clear()
        mp = account_ready_times.get("__mode_progress__")
        if isinstance(mp, dict):
            for _ak, prog in mp.items():
                if isinstance(prog, dict):
                    prog["batch_cooldown_pending"] = None
                    prog["skip_wait_pending"] = None
                    prog["target_wait_pending"] = False
    return cur_reset_ts


def was_wait_reset_since(base_dir: str, since_ts: float, account_ready_times: dict = None) -> bool:
    cur_reset = sync_wait_reset_from_disk(base_dir, account_ready_times=account_ready_times)
    return cur_reset > float(since_ts or 0.0)


def persist_recovery_checkpoint(base_dir: str, cycle_count: int, account_ready_times: dict, active_account_id: str = ""):
    """現在の周回・待機スケジュール・途中待機・URL/検索再開位置を原子的に永続化"""
    try:
        ready_map = {}
        resume_map = {}
        pending_waits_map = {}
        mode_progress_map = {}
        if isinstance(account_ready_times, dict):
            for k, v in account_ready_times.items():
                if str(k).startswith("__"):
                    continue
                if isinstance(v, (int, float)) and float(v) > 0.0:
                    ready_map[str(k)] = float(v)
            raw_res = account_ready_times.get("__resume_cursors__") or {}
            if isinstance(raw_res, dict):
                for rk, rv in raw_res.items():
                    if isinstance(rv, (list, tuple)) and len(rv) >= 2:
                        resume_map[str(rk)] = [str(rv[0]), int(rv[1])]
            raw_pw = account_ready_times.get("__pending_waits__") or {}
            if isinstance(raw_pw, dict):
                for pk, pv in raw_pw.items():
                    if isinstance(pv, dict) and float(pv.get("wake_at") or 0.0) > 0.0:
                        pending_waits_map[str(pk)] = dict(pv)
            raw_mp = account_ready_times.get("__mode_progress__") or {}
            if isinstance(raw_mp, dict):
                for mk, mv in raw_mp.items():
                    if isinstance(mv, dict):
                        mp_copy = dict(mv)
                        rem_tgts = mp_copy.get("remaining_targets")
                        if isinstance(rem_tgts, list) and len(rem_tgts) > 100:
                            mp_copy["remaining_targets"] = rem_tgts[:100]
                        mode_progress_map[str(mk)] = mp_copy
        with _WAIT_RESET_LOCK:
            guard_ts = _WAIT_RESET_STATE["wait_reset_at"]
        excel_fp = ""
        if isinstance(account_ready_times, dict):
            excel_fp = str(account_ready_times.get("__excel_fingerprint__") or "")
        save_runtime_recovery_state(
            base_dir,
            {
                "clean_stopped": False,
                "cycle_count": int(cycle_count),
                "active_account_id": str(active_account_id or ""),
                "excel_fingerprint": excel_fp,
                "account_ready_times": ready_map,
                "pending_waits": pending_waits_map,
                "resume_cursors": resume_map,
                "mode_progress": mode_progress_map,
            },
            reset_guard_ts=guard_ts,
        )
    except Exception:
        pass


def check_app_termination(base_dir: str = "", browser_ctrl = None) -> bool:
    """アプリ終了（ウィンドウ閉鎖または強制停止命令）を検知した場合、ブラウザを安全に閉じて即座に強制終了"""
    base = base_dir or get_base_dir()
    should_stop = False

    # 1. 停止ファイル (.stop) 検知
    stop_file = os.path.join(base, ".stop")
    if os.path.exists(stop_file):
        should_stop = True

    # 2. 親プロセス (GUIランチャー) 消失検知
    launcher_pid_str = os.environ.get("LAUNCHER_PID", "").strip()
    if not should_stop and launcher_pid_str and launcher_pid_str.isdigit():
        try:
            l_pid = int(launcher_pid_str)
            if sys.platform == "win32":
                import ctypes
                SYNCHRONIZE = 0x00100000
                process = ctypes.windll.kernel32.OpenProcess(SYNCHRONIZE, False, l_pid)
                if not process:
                    should_stop = True
                else:
                    ctypes.windll.kernel32.CloseHandle(process)
            else:
                try:
                    os.kill(l_pid, 0)
                except OSError:
                    should_stop = True
        except Exception:
            pass

    # 3. stdout パイプ閉鎖検知 (親プロセス終了時にパイプ切断)
    if not should_stop and launcher_pid_str:
        try:
            if sys.stdout is None or sys.stdout.closed:
                should_stop = True
        except Exception:
            pass

    if should_stop:
        try:
            if sys.stdout and not sys.stdout.closed:
                print("🛑 アプリ画面の閉鎖または停止命令を検知しました。現在の待機時間・途中位置を保持したままプロセスおよびブラウザを安全停止します...", flush=True)
        except Exception:
            pass
        try:
            mark_runtime_clean_stop(base, clear_cursors=False)
        except Exception:
            pass
        try:
            from ai_generator import AIDedicatedWindowManager
            AIDedicatedWindowManager.close_ai_window()
        except Exception:
            pass
        if browser_ctrl:
            try:
                browser_ctrl.close()
            except Exception:
                pass
        try:
            if sys.stdout and not sys.stdout.closed:
                sys.stdout.flush()
            if sys.stderr and not sys.stderr.closed:
                sys.stderr.flush()
        except Exception:
            pass
        os._exit(0)
    return False

log_lock = threading.Lock()
_thread_local = threading.local()

def set_current_logger(logger):
    _thread_local.logger = logger

def get_current_logger():
    return getattr(_thread_local, 'logger', None)

def log(msg: str, logger=None):
    touch_runtime_activity("running", str(msg or "")[:50])
    check_app_termination(get_base_dir())
    active_logger = logger or get_current_logger()
    with log_lock:
        if active_logger:
            active_logger.log(msg)
        else:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            try:
                print(f"[{now}] {msg}", flush=True)
            except (BrokenPipeError, OSError):
                check_app_termination(get_base_dir())
            except Exception:
                try:
                    enc = sys.stdout.encoding or "utf-8"
                    safe_msg = msg.encode(enc, errors="replace").decode(enc)
                    print(f"[{now}] {safe_msg}", flush=True)
                except Exception:
                    pass

def check_pause_state(stage: str = "", browser_ctrl = None):
    """
    一時停止フラグ (.pause) が存在する場合、ブラウザ画面を閉じることなく開いたまま一時停止する。
    アカウント編集や確認を行いたいユーザー向けの機能。
    """
    check_app_termination(get_base_dir(), browser_ctrl)
    if os.path.exists(PAUSE_FILE):
        touch_runtime_activity("paused", stage or "一時停止中")
        log("")
        log(f"⏸️ 【一時停止中】ブラウザ画面を開いたまま処理を一時停止しています ({stage})。")
        log("   💡 アカウントの編集・確認や設定変更を行ってください（※ブラウザウィンドウは開いたまま維持されます）。")
        log("   ▶️ 編集完了後、GUIの「▶️ 処理を再開」ボタンを押すか、.pause ファイルを削除すると自動で再開します。")
        while os.path.exists(PAUSE_FILE):
            touch_runtime_activity("paused", stage or "一時停止中")
            check_app_termination(get_base_dir(), browser_ctrl)
            time.sleep(0.5)
        touch_runtime_activity("running", stage or "再開")
        log("▶️ 【処理を再開しました】一時停止が解除されたため、次の処理を継続します。")
        log("")

def auto_rectify_interval(min_val: float, max_val: float) -> tuple[float, float]:
    """最小値と最大値が逆転していた場合に自動で整流する"""
    if min_val > max_val:
        log(f"⚠️ [警告] 待機間隔の最小値({min_val}秒)が最大値({max_val}秒)より大きいため、自動入れ替え整流を行いました。")
        return max_val, min_val
    return min_val, max_val

def extract_target_interval_seconds(acc_dict, default_min: float = 60.0, default_max: float = 120.0) -> tuple[float, float]:
    """
    Excel「アカウント情報.xlsx」から【ターゲット間BAN対策ランダムインターバル】(1件送信ごとの待機秒数) を確実に抽出
    優先探索カラム名:
    - 「ランダムインターバル最小(秒)」「ランダムインターバル最大(秒)」
    - 「BAN対策ランダムインターバル最小(秒)」「BAN対策ランダムインターバル最大(秒)」
    - 「ランダムインターバル最小」「ランダムインターバル最大」
    - 「送信間隔最小(秒)」「送信間隔最大(秒)」「送信最小」「送信最大」
    - 「BAN対策最小」「ターゲット待機最小」「target_interval_min」「target_interval_max」
    - 単一カラムでの「60-120」「60〜150」等の範囲指定
    ※ もし上記がなく「実行間隔最短(秒)」のみでかつ値が300秒以下の場合はフォールバックとして採用
    """
    if not isinstance(acc_dict, dict):
        return auto_rectify_interval(default_min, default_max)

    found_min = None
    found_max = None

    # 1. 単一列での「60〜120」「60-150」等の範囲入力チェック
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        if any(w in k_clean for w in ["ランダムインターバル", "ban対策", "送信間隔", "送信待機", "targetinterval"]):
            val_str = str(val).strip()
            match = re.search(r'(d+(?:.d+)?)s*(?:〜|~|-|,|:|to)s*(d+(?:.d+)?)', val_str)
            if match:
                try:
                    v1 = float(match.group(1))
                    v2 = float(match.group(2))
                    return auto_rectify_interval(v1, v2)
                except Exception:
                    pass

    # 2. 最小秒 / 最短秒カラムの探索 (ターゲット間ランダムインターバル)
    min_keywords = [
        "ランダムインターバル最小", "ban対策ランダムインターバル最小", "ban対策最小", 
        "送信間隔最小", "送信待機最小", "送信最小", "ターゲット待機最小", "ターゲット最小",
        "targetintervalmin", "target_min_sec", "target_min"
    ]
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        is_min_col = any(kw in k_clean for kw in min_keywords)
        if is_min_col and "最大" not in k_clean and "最長" not in k_clean and "max" not in k_clean:
            try:
                num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                if num_match:
                    found_min = float(num_match.group(0))
                    break
            except Exception:
                pass

    # 3. 最大秒 / 最長秒カラムの探索 (ターゲット間ランダムインターバル)
    max_keywords = [
        "ランダムインターバル最大", "ban対策ランダムインターバル最大", "ban対策最大", 
        "送信間隔最大", "送信待機最大", "送信最大", "ターゲット待機最大", "ターゲット最大",
        "targetintervalmax", "target_max_sec", "target_max"
    ]
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        is_max_col = any(kw in k_clean for kw in max_keywords)
        if is_max_col and "最小" not in k_clean and "最短" not in k_clean and "min" not in k_clean:
            try:
                num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                if num_match:
                    found_max = float(num_match.group(0))
                    break
            except Exception:
                pass

    # 4. 旧Excelとの後方互換性フォールバック（ランダムインターバル列が存在せず実行間隔のみが記載されている場合）
    if found_min is None or found_max is None:
        for k, val in acc_dict.items():
            if not k or val is None or str(val).strip() == "":
                continue
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if found_min is None and any(w in k_clean for w in ["実行間隔最短", "間隔最短", "最短秒数"]):
                try:
                    num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                    if num_match and float(num_match.group(0)) <= 300.0:
                        found_min = float(num_match.group(0))
                except Exception:
                    pass
            if found_max is None and any(w in k_clean for w in ["実行間隔最長", "間隔最長", "最長秒数"]):
                try:
                    num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                    if num_match and float(num_match.group(0)) <= 600.0:
                        found_max = float(num_match.group(0))
                except Exception:
                    pass

    final_min = found_min if found_min is not None else default_min
    final_max = found_max if found_max is not None else default_max
    return auto_rectify_interval(final_min, final_max)

def extract_account_interval_seconds(acc_dict, default_min: float = 300.0, default_max: float = 900.0) -> tuple[float, float]:
    """
    Excel「アカウント情報.xlsx」から【実行間隔】(全件完了後、次回このアカウントが周回起動するまでの待機時間) を確実に抽出
    優先探索カラム名:
    - 「実行間隔最短(秒)」「実行間隔最長(秒)」
    - 「実行間隔最短」「実行間隔最長」
    - 「周回間隔最短(秒)」「周回間隔最長(秒)」「アカウント間隔最短」「アカウント間隔最長」
    - 「間隔最短」「間隔最長」「account_interval_min」「account_interval_max」
    - 単一カラムでの「300-900」「600〜1800」等の範囲指定
    """
    if not isinstance(acc_dict, dict):
        return auto_rectify_interval(default_min, default_max)

    found_min = None
    found_max = None

    # 1. 単一列での「300〜900」「600-1800」等の範囲入力チェック
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        if any(w in k_clean for w in ["実行間隔", "周回間隔", "アカウント間隔", "サイクル間隔", "accountinterval"]):
            val_str = str(val).strip()
            match = re.search(r'(d+(?:.d+)?)s*(?:〜|~|-|,|:|to)s*(d+(?:.d+)?)', val_str)
            if match:
                try:
                    v1 = float(match.group(1))
                    v2 = float(match.group(2))
                    return auto_rectify_interval(v1, v2)
                except Exception:
                    pass

    # 2. 実行間隔最短 / 最小カラムの探索
    min_keywords = [
        "実行間隔最短", "実行間隔最小", "周回間隔最短", "周回間隔最小", 
        "アカウント間隔最短", "アカウント間隔最小", "サイクル間隔最短", "周回最短", 
        "account_interval_min", "cycle_min_sec", "acc_interval_min", "間隔最短"
    ]
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        # 「ランダムインターバル」「ban」を含まない実行間隔列を優先
        if "ランダム" in k_clean or "ban" in k_clean:
            continue
        is_min_col = any(kw in k_clean for kw in min_keywords) or (
            any(m in k_clean for m in ["最短", "最小", "min"]) and any(w in k_clean for w in ["実行", "周回", "アカウント", "間隔"])
        )
        if is_min_col and "最大" not in k_clean and "最長" not in k_clean and "max" not in k_clean:
            try:
                num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                if num_match:
                    found_min = float(num_match.group(0))
                    break
            except Exception:
                pass

    # 3. 実行間隔最長 / 最大カラムの探索
    max_keywords = [
        "実行間隔最長", "実行間隔最大", "周回間隔最長", "周回間隔最大", 
        "アカウント間隔最長", "アカウント間隔最大", "サイクル間隔最長", "周回最長", 
        "account_interval_max", "cycle_max_sec", "acc_interval_max", "間隔最長"
    ]
    for k, val in acc_dict.items():
        if not k or val is None or str(val).strip() == "":
            continue
        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
        if "ランダム" in k_clean or "ban" in k_clean:
            continue
        is_max_col = any(kw in k_clean for kw in max_keywords) or (
            any(m in k_clean for m in ["最長", "最大", "max"]) and any(w in k_clean for w in ["実行", "周回", "アカウント", "間隔"])
        )
        if is_max_col and "最小" not in k_clean and "最短" not in k_clean and "min" not in k_clean:
            try:
                num_match = re.search(r'd+(?:.d+)?', str(val).strip())
                if num_match:
                    found_max = float(num_match.group(0))
                    break
            except Exception:
                pass

    final_min = found_min if found_min is not None else default_min
    final_max = found_max if found_max is not None else default_max
    return auto_rectify_interval(final_min, final_max)

def extract_interval_seconds(acc_dict, default_min: float = 60.0, default_max: float = 120.0) -> tuple[float, float]:
    """後方互換用エイリアス: ターゲット間ランダムインターバルを返却"""
    return extract_target_interval_seconds(acc_dict, default_min, default_max)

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
    # URLプレフィックスの多重剥ぎ取り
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

    # クエリパラメータ・ハッシュ・末尾スラッシュの除去
    s = s.split("?")[0].split("#")[0].rstrip("/")
    if "/" in s:
        s = s.split("/")[0]
    return s.lstrip("@").strip()

def extract_display_name_from_text(raw_name: str, target_screen_name: str = "", fallback_to_id: bool = False) -> str:
    """
    アカウントの表示名（アカウント名）を抽出し、{name}さん に適した自然な呼称に整形
    例:
    - "限界OLちゃん" -> "限界OLちゃん"
    - "山田 太郎" -> "山田 太郎"
    - "山田太郎@副業マーケター" -> "山田太郎"
    - "田中｜SNS運用代行" -> "田中"
    - "佐藤 | AIエンジニア" -> "佐藤"
    - "@nxs7m" -> "" (fallback_to_id=False時) または "nxs7m" (fallback_to_id=True時)
    """
    clean_target = target_screen_name.lstrip("@").strip().lower()
    val = str(raw_name or "").strip()
    if not val:
        return target_screen_name.lstrip("@").strip() if fallback_to_id else ""
    
    # もしIDそのもの (@nxs7m または nxs7m) の場合
    if val.lstrip("@").strip().lower() == clean_target:
        return target_screen_name.lstrip("@").strip() if fallback_to_id else ""
    
    # 先頭の@や余分な空白を除去
    if val.startswith("@") and not any(sep in val for sep in ["｜", "|", "【", "◆", "★", "■", "／", "/"]):
        val = val.lstrip("@").strip()

    # 表示名の肩書き（@や|以降）をきれいに除去して呼称として自然にする
    for sep in ["@", "＠", "｜", "|", "【", "◆", "★", "■", "／", "/", "🔻", "⚡", "📌"]:
        if sep in val:
            prefix = val.split(sep)[0].strip()
            if len(prefix) >= 1:
                val = prefix
                break

    return val.strip()

def format_template_message(template: str, display_name: str = "", screen_name: str = "", preserve_unresolved: bool = False) -> str:
    """
    メッセージテンプレートの変数を置換:
    - {name}, {名前}, {アカウント名}: 自然な表示名（例: "限界OLちゃん", "山田太郎", "田中"）※IDではなく表示名
    - {full_name}, {表示名}: 肩書き付きの完全な表示名（例: "山田太郎@副業マーケター"）
    - {id}, {ユーザー名}: ユーザーID（@なし、例: "nxs7m"）
    - {mention}: メンション（例: "@nxs7m"）
    - preserve_unresolved: Trueの場合、display_nameが未確定なら{name}等を置換せずに保持（プロフィール画面で後から本物の表示名を取得して置換）
    """
    if not template:
        return ""
    clean_id = screen_name.lstrip("@").strip()
    clean_name = extract_display_name_from_text(display_name, clean_id, fallback_to_id=not preserve_unresolved)
    
    full_disp = str(display_name or "").strip()
    if full_disp.lstrip("@").lower() == clean_id.lower():
        full_disp = "" if preserve_unresolved else clean_id

    res = template
    # {id}, {ユーザー名}, {mention} は常に即時置換
    res = res.replace("{id}", clean_id)
    res = res.replace("{ユーザー名}", clean_id)
    res = res.replace("{mention}", f"@{clean_id}")

    if clean_name:
        res = res.replace("{name}", clean_name)
        res = res.replace("{名前}", clean_name)
        res = res.replace("{アカウント名}", clean_name)
    elif not preserve_unresolved:
        res = res.replace("{name}", clean_id)
        res = res.replace("{名前}", clean_id)
        res = res.replace("{アカウント名}", clean_id)

    if full_disp:
        res = res.replace("{full_name}", full_disp)
        res = res.replace("{表示名}", full_disp)
    elif not preserve_unresolved:
        res = res.replace("{full_name}", clean_id)
        res = res.replace("{表示名}", clean_id)

    # 「さんさん」や「様様」などの重複敬称を自動防止
    res = re.sub(r'さんさん(?=[^w]|$)', 'さん', res)
    res = re.sub(r'様様(?=[^w]|$)', '様', res)
    return res

def sanitize_filename(name: str) -> str:
    """Windowsで使用不可能な記号を安全なアンダースコアに置換"""
    clean = normalize_screen_name(name)
    if not clean:
        clean = re.sub(r'[\/*?:"<>|]', '_', str(name).strip())
    if not clean:
        clean = "unknown_account"
    return clean

def wait_for_account_interval(target_account_name: str, wait_seconds: float, min_sec: float, max_sec: float, base_dir: str, context_label: str = "", account_ready_times: dict = None) -> bool:
    """アカウントごとに設定された待機時間をカウントダウンし、到来したら実行を許可する。リセット検知時はTrueを返して即再開。"""
    if wait_seconds <= 0:
        return False
    log("")
    log(f"{'-'*60}")
    log(f"⏰ 【アカウント別待機タイマー】 アカウント [{target_account_name}]")
    log(f"   設定待機間隔: {min_sec:.0f}秒 〜 {max_sec:.0f}秒 （アカウント情報.xlsx 個別設定）")
    log(f"   待機時間: {wait_seconds:.1f} 秒 ({context_label})")
    log(f"   ☕ アカウント [{target_account_name}] の待機時間が来たら自動でブラウザを起動します...")
    log(f"{'-'*60}")
    
    start_t = time.time()
    last_log_t = start_t
    
    while True:
        elapsed = time.time() - start_t
        remaining = wait_seconds - elapsed
        if remaining <= 0:
            break

        if was_wait_reset_since(base_dir, start_t, account_ready_times=account_ready_times):
            log(f"⚡ 【待機時間リセット検知】GUIからのリセットを受け、[{target_account_name}] の残り待機({remaining:.0f}秒)を解除して直ちに開始します！")
            return True

        touch_runtime_activity("waiting", f"アカウント[{target_account_name}]待機")
        check_app_termination(base_dir)
        check_pause_state(f"アカウント [{target_account_name}] 待機中")

        now_t = time.time()
        # 10秒毎にログ進捗、残り5秒以下は毎秒カウントダウン表示
        if (remaining > 5.0 and now_t - last_log_t >= 10.0) or (remaining <= 5.0 and now_t - last_log_t >= 1.0):
            log(f"⏳ アカウント [{target_account_name}] 起動まで あと {max(1, int(round(remaining)))} 秒...")
            last_log_t = now_t

        time.sleep(min(0.25, max(0.05, remaining)))
        
    log(f"✨ アカウント [{target_account_name}] の待機時間が到来しました！")
    log(f"🚀 アカウント [{target_account_name}] のブラウザを起動します。")
    return False


def select_ready_first_candidate(candidates: list[tuple[float, int, dict]], now_ts: float):
    """
    (ready_at, acc_idx, item) の候補リストから、
    1) ready_at <= now_ts の準備完了済みアカウントを最優先（その中で最も早く準備できていた順）
    2) 全て待機中なら最も早く ready_at が到来するアカウントを優先
    """
    if not candidates:
        return None
    return min(candidates, key=lambda x: (0 if x[0] <= now_ts else 1, x[0], x[1]))


def compute_effective_ready_at(
    normal_ready_at: float,
    auto_delete_cfg: dict,
    acc_db_mgr: DatabaseManager,
    now_ts: float = None,
) -> tuple[float, bool]:
    """
    通常周回予定時刻(normal_ready_at)と自動削除キュー最短予定時刻を比較し、
    (実効起動予定時刻, 削除専用早期起動フラグ) を返す。
    """
    now = float(now_ts) if now_ts is not None else time.time()
    if not isinstance(auto_delete_cfg, dict) or acc_db_mgr is None:
        return normal_ready_at, False
    key_map = (("follow", "FOLLOW"), ("like", "LIKE"), ("reply", "REPLY"), ("quote", "QUOTE"))
    enabled_acts = [db_act for cfg_k, db_act in key_map if (auto_delete_cfg.get(cfg_k) or {}).get("enabled")]
    if not enabled_acts:
        return normal_ready_at, False
    earliest_del = acc_db_mgr.get_earliest_pending_delete_ts(enabled_actions=enabled_acts)
    if earliest_del is not None and normal_ready_at > now and earliest_del < normal_ready_at:
        return earliest_del, True
    return normal_ready_at, False


class RateLimitCooldownAbort(Exception):
    """レート制限・警告トークン検知による当該アカウントの即時安全停止"""
    pass


def _compute_rate_limit_pause_hours(cooldown_hours_cfg: float) -> float:
    """
    待機時間(時間)を実休止時間(時間)へ変換。
    <= 0 の場合は「当日停止（翌日00:15〜00:45頃まで待機、最低2時間保証）」。
    """
    try:
        cfg_h = float(cooldown_hours_cfg)
    except Exception:
        cfg_h = 12.0
    if cfg_h <= 0.0:
        now_dt = datetime.now()
        next_day_base = (now_dt + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
        resume_dt = next_day_base + timedelta(minutes=random.randint(15, 45))
        diff_hours = (resume_dt - now_dt).total_seconds() / 3600.0
        return max(2.0, diff_hours)
    return max(0.1, cfg_h)


def _normalize_text_for_similarity(text: str) -> str:
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = re.sub(r"https?://\S+", " ", s)
    s = re.sub(r"@[A-Za-z0-9_]+", " ", s)
    s = re.sub(r"\{[^}]+\}", " ", s)
    s = s.lower()
    s = re.sub(r"\s+", "", s)
    return s


def _bigram_set(norm_text: str) -> set[str]:
    if not norm_text:
        return set()
    if len(norm_text) < 2:
        return {norm_text}
    return {norm_text[i:i + 2] for i in range(len(norm_text) - 1)}


def _compute_text_similarity(text_a: str, text_b: str) -> float:
    na = _normalize_text_for_similarity(text_a)
    nb = _normalize_text_for_similarity(text_b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    seq_ratio = difflib.SequenceMatcher(None, na, nb).ratio()
    ba = _bigram_set(na)
    bb = _bigram_set(nb)
    union_len = len(ba | bb)
    jacc = (len(ba & bb) / union_len) if union_len > 0 else 0.0
    return max(seq_ratio, 0.55 * seq_ratio + 0.45 * jacc)


def _find_max_similarity(candidate_text: str, recent_texts: list[str]) -> tuple[float, str]:
    best_sim = 0.0
    best_prev = ""
    for prev in (recent_texts or []):
        sim = _compute_text_similarity(candidate_text, prev)
        if sim > best_sim:
            best_sim = sim
            best_prev = str(prev or "")
    return best_sim, best_prev


def apply_natural_text_variation(text: str, recent_texts: list[str] = None) -> str:
    """
    URL・@メンション・{プレースホルダ} を保護したまま、
    直近送信文面との類似度を下げる自然な表現バリエーションを適用する。
    """
    raw = str(text or "").strip()
    if not raw:
        return raw

    protected_tokens: list[str] = []

    def _protect(match):
        idx = len(protected_tokens)
        protected_tokens.append(match.group(0))
        return f"\uE000XTOK{idx}\uE001"

    masked = re.sub(r"https?://\S+|@[A-Za-z0-9_]+|\{[^}]+\}", _protect, raw)

    def _restore(s: str) -> str:
        out = s
        for idx, tok in enumerate(protected_tokens):
            out = out.replace(f"\uE000XTOK{idx}\uE001", tok)
        return out

    swap_groups = [
        ("はじめまして！", ["突然のご連絡失礼いたします。", "はじめまして、失礼します。", "こんにちは！突然失礼いたします。"]),
        ("はじめまして。", ["突然のご連絡失礼いたします。", "はじめまして、失礼します。", "お忙しいところ失礼いたします。"]),
        ("はじめまして", ["突然失礼いたします", "こんにちは、失礼します"]),
        ("突然のDM失礼いたします", ["急なご連絡失礼します", "突然メッセージをお送りし失礼いたします"]),
        ("突然のご連絡失礼いたします", ["急なご連絡となり恐れ入ります", "お忙しいところご連絡失礼します"]),
        ("失礼いたします", ["失礼します", "恐れ入ります"]),
        ("失礼します", ["失礼いたします", "お邪魔します"]),
        ("いつもありがとうございます", ["日頃の発信ありがとうございます", "いつも拝見し感謝しております"]),
        ("ありがとうございます！", ["感謝いたします！", "ありがとうございます。", "とても嬉しく思います✨"]),
        ("ありがとうございます", ["感謝いたします", "ありがたく存じます"]),
        ("参考になります", ["とても勉強になります", "非常に共感しました", "なるほどと思いました"]),
        ("勉強になります", ["とても参考になります", "深い学びになりました"]),
        ("素敵ですね", ["素晴らしいですね", "とても魅力的ですね"]),
        ("素晴らしいですね", ["素敵ですね", "とても良いですね"]),
        ("今後ともよろしくお願いいたします", ["これからもどうぞよろしくお願いします", "引き続きよろしくお願いいたします"]),
        ("よろしくお願いいたします", ["よろしくお願いします", "どうぞよろしくお願いいたします"]),
        ("よろしくお願いします", ["よろしくお願いいたします", "今後ともよろしくお願いします"]),
    ]

    lead_softeners = [
        "もしよろしければ、",
        "お時間のある際に、",
        "差し支えなければ、",
    ]
    tail_softeners = [
        "お時間のある時にご確認いただけますと幸いです。",
        "ぜひ一度チェックしてみてください。",
        "今後とも陰ながら応援しております。",
    ]

    candidates: list[str] = []
    # 1) 言い回し単体置換バリエーション
    for src, alts in swap_groups:
        if src in masked:
            for alt in alts:
                candidates.append(masked.replace(src, alt, 1))

    # 2) 末尾記号・改行の微変化＋クッション句組み合わせ
    base_variants = [masked] + list(candidates[:8])
    for bv in base_variants:
        if bv.endswith("！"):
            candidates.append(bv[:-1] + "。")
            candidates.append(bv[:-1] + "✨")
        elif bv.endswith("。"):
            candidates.append(bv[:-1] + "！")
        elif bv.endswith("✨"):
            candidates.append(bv[:-1] + "。")

        # 冒頭に柔らかいクッション句を添える (既に含まれていない場合のみ)
        if not any(ls in bv for ls in lead_softeners) and len(bv) >= 12:
            if not bv.startswith("\n"):
                for ls in lead_softeners[:2]:
                    if "\n" in bv:
                        first_line, rest = bv.split("\n", 1)
                        if len(first_line.strip()) >= 8 and not any(g in first_line for g in ["さん", "様", "こんにちは", "はじめまして"]):
                            candidates.append(f"{ls}{first_line}\n{rest}")
                        else:
                            candidates.append(f"{first_line}\n{ls}{rest}")
                    else:
                        candidates.append(f"{ls}{bv}")

        # 末尾に自然な締めのひとことを添える
        if not any(ts[:8] in bv for ts in tail_softeners):
            for ts in tail_softeners:
                sep = " " if "\n" not in bv else "\n"
                candidates.append(f"{bv.rstrip()}{sep}{ts}")

    # 重複除去しつつ復元・検証
    restored_candidates: list[str] = []
    seen = {raw}
    for c in candidates:
        rc = _restore(c).strip()
        if not rc or rc in seen:
            continue
        if ("\uE000XTOK" in rc) or ("\uE001" in rc):
            continue
        seen.add(rc)
        restored_candidates.append(rc)

    if not restored_candidates:
        return raw

    if recent_texts:
        scored = []
        for rc in restored_candidates:
            sim, _ = _find_max_similarity(rc, recent_texts)
            scored.append((sim, len(rc), rc))
        scored.sort(key=lambda x: (x[0], abs(x[1] - len(raw))))
        best_sim_val = scored[0][0]
        top_pool = [x[2] for x in scored if x[0] <= best_sim_val + 0.03]
        return random.choice(top_pool[:3]) if top_pool else scored[0][2]

    return random.choice(restored_candidates[:5])



def run_single_cycle(config_mgr, global_db_mgr, base_dir, cycle_count: int = 1, account_ready_times: dict = None) -> tuple[float, float]:
    if account_ready_times is None:
        account_ready_times = {}
    sync_wait_reset_from_disk(base_dir, account_ready_times=account_ready_times)
    try:
        config_mgr.repair_all_excel_styles_if_needed()
    except Exception:
        pass
    account_resume_state = account_ready_times.setdefault("__resume_cursors__", {})
    account_pending_waits = account_ready_times.setdefault("__pending_waits__", {})
    account_mode_progress = account_ready_times.setdefault("__mode_progress__", {})
    try:
        cur_global_excel_fp = config_mgr.compute_global_excel_fingerprint()
        prev_global_excel_fp = str(account_ready_times.get("__excel_fingerprint__") or "")
        if cur_global_excel_fp:
            if prev_global_excel_fp and prev_global_excel_fp != cur_global_excel_fp:
                log("🔄 【最新Excel検知】Excelファイルの更新・削除・切り抜き・移動を検出したため、前回引き継ぎキャッシュ（途中再開位置・残ターゲット）をクリアして最新Excelを読み込みます。")
                account_resume_state.clear()
                account_mode_progress.clear()
                account_ready_times.pop("__recovery_priority_account__", None)
            account_ready_times["__excel_fingerprint__"] = cur_global_excel_fp
    except Exception:
        pass
    cycle_min_sec = 60.0
    cycle_max_sec = 120.0

    try:
        log(f"1. 設定ファイル (アカウント情報.xlsx) を読み込んでいます... (第 {cycle_count} 周回)")
        accounts = config_mgr.load_accounts()
        if not accounts:
            log("❌ アカウント設定が1件も取得できませんでした。Excelを確認してください。")
            return cycle_min_sec, cycle_max_sec
        _cyc_acc_labels = []
        for _idx_a, _acc_r in enumerate(accounts, start=1):
            _raw_a = ""
            for _ka, _va in _acc_r.items():
                if _ka and _va is not None and str(_va).strip() != "":
                    _kca = str(_ka).replace(" ", "").replace("　", "").replace("_", "").lower()
                    if any(kw in _kca for kw in ["アカウントid", "アカウント名", "ユーザー名", "id"]):
                        _raw_a = str(_va).strip()
                        break
            _clean_a = normalize_screen_name(_raw_a) or f"acc_{_idx_a}"
            _cyc_acc_labels.append(f"{_idx_a}.@{_clean_a}")
        log(f"   👥 【登録アカウント読込】合計 {len(accounts)}個 のアカウントを検出しました: {', '.join(_cyc_acc_labels)}")

        dm_templates = config_mgr.load_dm_templates()
        reply_templates = config_mgr.load_reply_templates()
        quote_templates = config_mgr.load_quote_templates()
        log(f"   DMテンプレート: {len(dm_templates)}件 / リプライテンプレート: {len(reply_templates)}件 / 引用RT: {len(quote_templates)}件")

        search_keywords_map = {k: config_mgr.load_search_keywords(action_type=k) for k in ("dm", "reply", "quote")}
        reply_urls_map = {k: config_mgr.load_reply_urls(action_type=k) for k in ("dm", "reply", "quote")}
        follow_urls_map = {k: config_mgr.load_follow_urls(action_type=k) for k in ("dm", "reply", "quote")}
        search_keywords = config_mgr.load_search_keywords()
        reply_urls = config_mgr.load_reply_urls()
        follow_urls = config_mgr.load_follow_urls()
        log(
            f"   読込設定: 検索キーワード(DM:{len(search_keywords_map['dm'])}/リプライ:{len(search_keywords_map['reply'])}/引用RT:{len(search_keywords_map['quote'])}) | "
            f"リプライURL(DM:{len(reply_urls_map['dm'])}/リプライ:{len(reply_urls_map['reply'])}/引用RT:{len(reply_urls_map['quote'])}) | "
            f"フォローURL(DM:{len(follow_urls_map['dm'])}/リプライ:{len(follow_urls_map['reply'])}/引用RT:{len(follow_urls_map['quote'])})"
        )

    except Exception as e:
        log(f"❌ 設定ファイル読み込みエラー: {e}")
        traceback.print_exc()
        return cycle_min_sec, cycle_max_sec

    # 2. アカウント設定ヘルパー関数
    def get_acc_val(acc_dict, keywords, default=""):
        for k, val in acc_dict.items():
            if not k or val is None or str(val).strip() == "":
                continue
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(kw.lower() in k_clean for kw in keywords):
                s = str(val).strip()
                if s.endswith(".0") and s[:-2].isdigit():
                    return s[:-2]
                return s
        return default

    def get_acc_num(acc_dict, keywords, default_val=60.0):
        for k, val in acc_dict.items():
            if not k or val is None or str(val).strip() == "":
                continue
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(kw in k_clean for kw in keywords):
                try:
                    return float(str(val).strip())
                except:
                    pass
        return default_val

    # 3. 各アカウント実行関数 (1窓ローテーション & 2窓同時並列モード両対応)
    total_acc_count = len(accounts)
    health_mgr = AccountHealthManager(base_dir)
    low_spec_mode = is_low_spec_mode_enabled()
    headless_mode = is_headless_mode_enabled()
    simultaneous_guard = is_simultaneous_guard_enabled()
    stealth_env_guard = is_stealth_env_guard_enabled()
    startup_warmup_mode = get_startup_warmup_mode()
    cycle_executed_count = 0
    cycle_executed_lock = threading.Lock()
    slot_waiters_lock = threading.Lock()
    slot_waiters_count = 0

    def acquire_slot_with_abort(sem, acc_label: str, slot_num: int, reason_label: str = "起動") -> bool:
        nonlocal slot_waiters_count
        if sem is None:
            return False
        if sem.acquire(blocking=False):
            return True
        with slot_waiters_lock:
            slot_waiters_count += 1
            q_pos = slot_waiters_count
        log(f"⏳ 【並列枠待機中】アカウント [{acc_label}] ({reason_label}) — 上限枠が稼働中のため空き枠を待機中（待機列: {q_pos}件）...")
        try:
            while True:
                check_app_termination(base_dir)
                check_pause_state(f"{acc_label} window枠待機中")
                if sem.acquire(timeout=0.5):
                    log(f"✨ 【window枠取得】空き枠ができたため アカウント [{acc_label}] を開始します（スロット{slot_num}取得完了）。")
                    return True
        finally:
            with slot_waiters_lock:
                slot_waiters_count = max(0, slot_waiters_count - 1)

    def _extract_clean_id_from_row(acc_dict: dict, idx: int) -> tuple[str, str]:
        raw_id = get_acc_val(acc_dict, ["アカウントid", "アカウント名", "ユーザー名", "id"], "").strip() or f"アカウント#{idx}"
        raw_clean = raw_id.replace(" ", "").replace("　", "").lower()
        if raw_clean in ["モード", "モード名", "モード名称", "番号", "1", "2", "3", "4", "5", "※備考", "※使い方", "※複数指定の例"]:
            return "", raw_id
        if raw_id.startswith("【") or raw_id.startswith("※") or raw_id.startswith("(") or raw_id.startswith("（"):
            return "", raw_id
        return (normalize_screen_name(raw_id) or f"acc_{idx}"), raw_id

    class OneWindowYieldToOtherAccount(Exception):
        """1窓モードで長時間待機に入る際、他アカウントへターンを譲って一時中断する例外"""
        def __init__(self, wait_sec: float, resume_act_key: str = "", resume_mode_idx: int = 0, reason: str = ""):
            super().__init__(reason or f"Yield 1-window slot for {wait_sec:.1f}s")
            self.wait_sec = max(0.0, float(wait_sec or 0.0))
            self.resume_act_key = resume_act_key
            self.resume_mode_idx = max(0, int(resume_mode_idx or 0))
            self.reason = reason

    def process_single_account(
        acc,
        acc_idx: int,
        total_acc_count: int,
        active_slot: int = 1,
        slot_semaphore=None,
        skip_interval_wait: bool = False,
        delete_only_mode: bool = False,
        has_other_sooner_fn=None,
    ):
        nonlocal cycle_executed_count
        def get_acc_val(acc_dict, keywords, default=""):
            for k, val in acc_dict.items():
                if not k or val is None or str(val).strip() == "":
                    continue
                k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                if any(kw.lower() in k_clean for kw in keywords):
                    s = str(val).strip()
                    if s.endswith(".0") and s[:-2].isdigit():
                        return s[:-2]
                    return s
            return default

        raw_account_id = get_acc_val(acc, ["アカウントid", "アカウント名", "ユーザー名", "id"], "").strip() or f"アカウント#{acc_idx}"
        
        # モード説明行や注記行の確実なスキップ判定
        raw_id_clean = raw_account_id.replace(" ", "").replace("　", "").lower()
        if raw_id_clean in ["モード", "モード名", "モード名称", "番号", "1", "2", "3", "4", "5", "※備考", "※使い方", "※複数指定の例"]:
            return min_sec if 'min_sec' in locals() else 60.0, max_sec if 'max_sec' in locals() else 120.0
        if raw_account_id.startswith("【") or raw_account_id.startswith("※") or raw_account_id.startswith("(") or raw_account_id.startswith("（"):
            return min_sec if 'min_sec' in locals() else 60.0, max_sec if 'max_sec' in locals() else 120.0

        clean_account_id = normalize_screen_name(raw_account_id) or f"acc_{acc_idx}"
        account_id = clean_account_id

        # ★ 要件対応: 実行されたアカウントごとに logフォルダ/アカウント名.log と dbフォルダ/アカウント名.DB を生成
        acc_logger = AccountLogger(clean_account_id, base_dir)
        acc_db_path = get_account_db_path(base_dir, clean_account_id)
        db_mgr = DatabaseManager(acc_db_path)

        set_current_logger(acc_logger)

        auth_token = get_acc_val(acc, ["auth_token", "authtoken", "セッションid", "session_id", "token", "クッキー", "cookie"], "").strip()
        password = get_acc_val(acc, ["アカウントpw", "アカウントパスワード", "パスワード", "password", "pass", "pw"], "").strip()

        # アカウント専用Excel (例: wqwq1320.xlsx) から個別動作設定 (動作設定DM/リプライ/引用リツイート または 旧動作設定) を読込
        acc_target_path = config_mgr.get_target_path_for_account(clean_account_id)
        acc_settings = config_mgr.load_account_settings(clean_account_id, target_path_override=acc_target_path, fallback_acc=acc)
        per_action_cfg = acc_settings.get("per_action") or {}
        has_split_action_sheets = any(
            k in per_action_cfg and isinstance(per_action_cfg[k], dict)
            for k in ("dm", "reply", "quote")
        )

        def _action_domain_for_key(ak: str) -> str:
            akl = str(ak or "").strip().lower()
            if "dm" in akl:
                return "dm"
            if "quote" in akl or "引用" in akl:
                return "quote"
            if "reply" in akl or "リプライ" in akl:
                return "reply"
            return ""

        def _pick_domain_source(domain_key: str) -> dict:
            if domain_key and isinstance(per_action_cfg.get(domain_key), dict) and per_action_cfg[domain_key]:
                return per_action_cfg[domain_key]
            return acc_settings

        def _resolve_domain_bundle(domain_key: str) -> dict:
            src = _pick_domain_source(domain_key)
            base_src = acc_settings

            def _get(k: str, default=None):
                v = src.get(k)
                if v is None:
                    v = base_src.get(k, default)
                return default if v is None else v

            t_min = float(_get("target_min_sec", 60.0))
            t_max = float(_get("target_max_sec", 150.0))
            if t_min > t_max:
                t_min, t_max = t_max, t_min

            tf_c = src.get("target_filter") if isinstance(src.get("target_filter"), dict) else (base_src.get("target_filter") or {})
            sb_c = src.get("skip_behavior") if isinstance(src.get("skip_behavior"), dict) else (base_src.get("skip_behavior") or {})
            sg_c = src.get("safety_guard") if isinstance(src.get("safety_guard"), dict) else (base_src.get("safety_guard") or {})
            ad_c = src.get("anti_detection") if isinstance(src.get("anti_detection"), dict) else (base_src.get("anti_detection") or {})
            del_c = src.get("auto_delete") if isinstance(src.get("auto_delete"), dict) else (base_src.get("auto_delete") or {})

            sb_retry_en = bool(sb_c.get("retry_same_ai_enabled", True))
            try:
                sb_retry_cnt = max(1, int(sb_c.get("retry_same_ai_count", 3) or 1))
            except Exception:
                sb_retry_cnt = 3
            try:
                sw_min = max(0.0, float(sb_c.get("skip_wait_min_minutes", 0.0) or 0.0))
            except Exception:
                sw_min = 0.0
            try:
                sw_max = max(0.0, float(sb_c.get("skip_wait_max_minutes", 0.0) or 0.0))
            except Exception:
                sw_max = 0.0
            if sw_min > sw_max:
                sw_min, sw_max = sw_max, sw_min

            try:
                cd_hrs = max(0.0, float(sg_c.get("rate_limit_cooldown_hours", 12.0)))
            except Exception:
                cd_hrs = 12.0
            try:
                sb_days_val = sg_c.get("shadowban_cooldown_days", 7.0)
                sb_days = max(0.0, float(7.0 if sb_days_val is None else sb_days_val))
            except Exception:
                sb_days = 7.0

            ng_words_raw = base_src.get("ai_output_ng_words") if src.get("ai_output_ng_words") is None else src.get("ai_output_ng_words")
            raw_ng_out = list(ng_words_raw or [])
            ai_out_ng_en = bool(sb_c.get("ai_output_ng_check_enabled", True))

            tf_m = normalize_target_filter_mode(tf_c.get("mode", "off"))
            tf_tc = str(tf_c.get("target_condition") or "").strip()
            tf_ec = str(tf_c.get("exclude_condition") or "").strip()
            tf_ng = parse_ng_words_list(tf_c.get("ng_words", ""))
            tf_fp = bool(tf_c.get("fetch_profile_and_posts", True))
            tf_snf = bool(tf_c.get("strict_no_fallback", True))

            dm_p = str(_get("dm_passcode", "") or "").strip()
            if not dm_p:
                dm_p = get_acc_val(acc, ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "暗号化dm", "pin", "dmpin", "復号", "2fa", "認証コード", "dmpasscode", "passcode"], "").strip()
            if not dm_p:
                try:
                    from db_manager import get_saved_passcodes
                    saved_passes = get_saved_passcodes(base_dir)
                    dm_p = saved_passes.get(clean_account_id, "") or saved_passes.get(normalize_screen_name(account_id), "") or saved_passes.get(str(account_id).strip(), "")
                except Exception:
                    pass

            return {
                "target_mode": _get("target_mode") or get_acc_val(acc, ["取得モード", "対象取得モード", "ターゲットモード", "検索モード", "モード", "抽出モード"], "").strip(),
                "scroll_limit": int(_get("scroll_limit", 5)),
                "target_read_limit": int(_get("target_count", 15)),
                "reply_url_loop_limit": max(0, int(_get("reply_url_loop_limit", 0))),
                "reply_parent_hop_limit": max(0, int(_get("reply_parent_hop_limit", 15))),
                "block_media": "1" if low_spec_mode else normalize_media_block_mode(_get("block_media", "2"), default="2"),
                "active_hours": str(_get("active_hours", "") or get_acc_val(acc, ["投稿時間", "稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours"], "") or "").strip(),
                "memo": str(_get("memo", "") or "").strip(),
                "fixed_daily_max": max(0, int(_get("fixed_daily_max", 0) or 0)),
                "ai_daily_max": max(0, int(_get("ai_daily_max", 0) or 0)),
                "dm_passcode": dm_p,
                "ai_engine": _get("ai_engine", "gemini"),
                "ai_model": str(_get("ai_model", "") or "").strip(),
                "ai_fallback_models": str(_get("ai_fallback_models", "") or "").strip(),
                "ai_dedicated_window": bool(_get("ai_dedicated_window", True)),
                "ai_api_key": str(_get("ai_api_key", "") or ""),
                "ai_prompt": str(_get("ai_prompt", "") or ""),
                "target_min_sec": t_min,
                "target_max_sec": t_max,
                "anti_detection": ad_c,
                "auto_delete": del_c,
                "tf_mode": tf_m,
                "tf_target_cond": tf_tc,
                "tf_exclude_cond": tf_ec,
                "tf_ng_words": tf_ng,
                "tf_fetch_profile": tf_fp,
                "tf_strict_no_fallback": tf_snf,
                "tf_signature": (tf_m, tf_tc, tf_ec, tuple(tf_ng), tf_fp),
                "skip_retry_enabled": sb_retry_en,
                "skip_retry_count": sb_retry_cnt,
                "eff_same_ai_attempts": sb_retry_cnt if sb_retry_en else 1,
                "skip_wait_min_min": sw_min,
                "skip_wait_max_min": sw_max,
                "record_db_on_skip": bool(sb_c.get("record_db_on_skip", False)),
                "ai_output_ng_check_enabled": ai_out_ng_en,
                "eff_ai_output_ng_words": raw_ng_out if ai_out_ng_en else [],
                "sg_rate_limit_stop": bool(sg_c.get("rate_limit_immediate_stop", True)),
                "sg_cooldown_hours": cd_hrs,
                "sg_organic_browsing": bool(sg_c.get("organic_browsing_enabled", True)),
                "sg_duplicate_guard": bool(sg_c.get("duplicate_text_guard_enabled", True)),
                "sg_shadowban_check": bool((base_src.get("safety_guard") or sg_c).get("shadowban_check_enabled", True)) if base_src.get("common_sheet_found") else bool(sg_c.get("shadowban_check_enabled", True)),
                "sg_shadowban_days": sb_days,
                "sg_shadowban_appeal": str((base_src.get("safety_guard") or sg_c).get("shadowban_appeal_text") or "").strip(),
            }

        anti_det_cfg = acc_settings.get("anti_detection", {}) or {}
        _sb_override = anti_det_cfg.get("show_browser")
        eff_headless_mode = headless_mode if _sb_override is None else (not bool(_sb_override))
        _sg_override = anti_det_cfg.get("simultaneous_guard")
        eff_simultaneous_guard = simultaneous_guard if _sg_override is None else bool(_sg_override)
        _st_override = anti_det_cfg.get("stealth_env_guard")
        eff_stealth_env_guard = stealth_env_guard if _st_override is None else bool(_st_override)
        _wu_override = str(anti_det_cfg.get("warmup_mode") or "").strip().lower()
        eff_warmup_mode = _wu_override if _wu_override in ("always", "startup_only", "wait_only", "migration", "off") else startup_warmup_mode

        _init_bundle = _resolve_domain_bundle("")
        dm_passcode = _init_bundle["dm_passcode"]
        target_mode = _init_bundle["target_mode"]
        scroll_limit = _init_bundle["scroll_limit"]
        target_read_limit = _init_bundle["target_read_limit"]
        reply_url_loop_limit = _init_bundle["reply_url_loop_limit"]
        reply_parent_hop_limit = _init_bundle["reply_parent_hop_limit"]
        block_media = _init_bundle["block_media"]
        active_hours_spec = _init_bundle["active_hours"]
        ai_engine = _init_bundle["ai_engine"]
        ai_model = _init_bundle["ai_model"]
        ai_fallback_models = _init_bundle["ai_fallback_models"]
        ai_dedicated_window = _init_bundle["ai_dedicated_window"]
        ai_api_key = _init_bundle["ai_api_key"]
        ai_prompt_extra = _init_bundle["ai_prompt"]

        # サーキットブレーカー / 稼働時間帯の事前チェック (Chrome起動前に判定して省メモリ)
        is_paused, pause_info = health_mgr.is_paused(clean_account_id)
        if is_paused:
            rem_min = max(1, int((float(pause_info.get("paused_until") or 0) - time.time()) // 60) + 1)
            log(f"⛔ [自動休止スキップ] アカウント [@{clean_account_id}] は一時休止中のためスキップします（残り約{rem_min}分 / 理由: {pause_info.get('pause_reason', '異常検知')}）")
            set_current_logger(None)
            return min_sec if 'min_sec' in locals() else 60.0, max_sec if 'max_sec' in locals() else 120.0

        within_hours, _until_sec = is_within_active_hours(active_hours_spec)
        if not within_hours:
            hrs_min = max(1, int(_until_sec // 60))
            log(f"🌙 [稼働時間外スキップ] アカウント [@{clean_account_id}] は稼働時間帯 ({active_hours_spec}) 外のためブラウザを起動せずスキップします（次回開始まで約{hrs_min}分）")
            set_current_logger(None)
            return min_sec if 'min_sec' in locals() else 60.0, max_sec if 'max_sec' in locals() else 120.0

        target_min_sec = _init_bundle["target_min_sec"]
        target_max_sec = _init_bundle["target_max_sec"]

        # アクション個別設定の取得 (DM, いいね, フォロー, リプライ, 引用RT, リプライAI生成, 引用RT AI生成)
        actions_cfg = acc_settings.get("actions", {})
        dm_cfg = actions_cfg.get("dm", {})
        like_cfg = actions_cfg.get("like", {})
        follow_cfg = actions_cfg.get("follow", {})
        reply_cfg = actions_cfg.get("reply", {})
        quote_cfg = actions_cfg.get("quote", {})
        reply_ai_cfg = actions_cfg.get("reply_ai", {})
        quote_ai_cfg = actions_cfg.get("quote_ai", {})

        def _format_days_hours(rem_sec: float) -> str:
            total_min = max(1, int(rem_sec // 60) + 1)
            days_i = total_min // (24 * 60)
            hrs_i = (total_min % (24 * 60)) // 60
            mins_i = total_min % 60
            if days_i > 0:
                return f"{days_i}日{hrs_i}時間"
            if hrs_i > 0:
                return f"{hrs_i}時間{mins_i}分"
            return f"{mins_i}分"

        def _resolve_effective_shadowban_cfg() -> tuple[bool, float]:
            if acc_settings.get("common_sheet_found"):
                common_sg = acc_settings.get("safety_guard") or {}
                chk = bool(common_sg.get("shadowban_check_enabled", True))
                try:
                    c_days_raw = common_sg.get("shadowban_cooldown_days", 7.0)
                    c_days = max(0.0, float(7.0 if c_days_raw is None else c_days_raw))
                except Exception:
                    c_days = 7.0
                return chk, c_days

            enabled_chk_candidates = []
            days_candidates = []
            for dom_k in ("reply", "quote", "dm"):
                p_dom = per_action_cfg.get(dom_k)
                if not isinstance(p_dom, dict):
                    continue
                act_en = bool((p_dom.get("action") or {}).get("enabled", False))
                sg_dom = p_dom.get("safety_guard") or {}
                if act_en:
                    if "shadowban_check_enabled" in sg_dom:
                        enabled_chk_candidates.append(bool(sg_dom.get("shadowban_check_enabled", True)))
                    if sg_dom.get("shadowban_cooldown_days") is not None:
                        try:
                            days_candidates.append(max(0.0, float(sg_dom.get("shadowban_cooldown_days", 7.0))))
                        except Exception:
                            pass
            eff_chk = any(enabled_chk_candidates) if enabled_chk_candidates else bool(_init_bundle.get("sg_shadowban_check", True))
            eff_days = days_candidates[0] if days_candidates else float(_init_bundle.get("sg_shadowban_days", 7.0))
            return eff_chk, max(0.0, eff_days)

        eff_sb_check_enabled, eff_sb_cooldown_days = _resolve_effective_shadowban_cfg()
        dm_incoming_cfg = (per_action_cfg.get("dm") or {}).get("incoming_reply") or {}
        reply_incoming_cfg = (per_action_cfg.get("reply") or {}).get("incoming_reply") or {}
        dm_mode_is_on = bool(dm_cfg.get("enabled", False)) or bool(dm_incoming_cfg.get("enabled", False))
        pre_sb_in_cooldown, pre_sb_info = health_mgr.get_shadowban_state(
            clean_account_id,
            cooldown_days_override=eff_sb_cooldown_days,
        )
        if pre_sb_in_cooldown and not dm_mode_is_on and not delete_only_mode:
            rem_txt = _format_days_hours(float(pre_sb_info.get("remaining_sec") or 0.0))
            log(f"🛡️ [シャドウバン放置スキップ] アカウント [@{clean_account_id}] はシャドウバン復旧待機期間中です（残り約{rem_txt} / DMモードOFFのためリプライ・いいね・フォローを停止して放置中）")
            set_current_logger(None)
            return min_sec if 'min_sec' in locals() else 60.0, max_sec if 'max_sec' in locals() else 120.0

        def parse_mode_list(raw_mode_val: str) -> list[tuple[str, str]]:
            raw_s = unicodedata.normalize("NFKC", str(raw_mode_val or "")).strip()
            raw_s = raw_s.replace("\r\n", "\n").replace("\r", "\n")
            raw_s = re.sub(r'\n+\s*(url)\b', r'\1', raw_s, flags=re.IGNORECASE)
            mode_clean = raw_s.replace(chr(10), ",").replace("　", " ")
            parts = [p.strip() for p in re.split(r'[,、+/|]', mode_clean) if p.strip()]
            parsed = []
            for part in parts:
                p_clean = part.replace(" ", "").replace("(", "(").replace(")", ")").lower()
                if p_clean == "url":
                    continue
                if any(k in p_clean for k in ["リプライ", "リプ", "reply", "with_replies"]):
                    parsed.append(("URL_REPLY", f"URLリスト（リプライ） ({part})"))
                elif ("home" in p_clean or "ホーム" in p_clean) and any(k in p_clean for k in ["フォロー中", "following"]):
                    parsed.append(("HOME_FOLLOWING", f"HOMEフォロー中 ({part})"))
                elif "home" in p_clean or "ホーム" in p_clean:
                    parsed.append(("HOME_FOR_YOU", f"HOMEおすすめ ({part})"))
                elif any(k in p_clean for k in ["フォロー", "follow"]) and "相互" not in p_clean:
                    parsed.append(("URL_FOLLOW", f"URLリスト（フォロー） ({part})"))
                elif any(k in p_clean for k in ["話題の検索", "話題を検索"]) or p_clean in ["話題", "top", "人気", "foryou", "for_you"]:
                    parsed.append(("EXPLORE_TOPICS", f"話題の検索 ({part})"))
                elif "検索話題" in p_clean or (("検索" in p_clean or "キーワード" in p_clean) and any(k in p_clean for k in ["話題", "top", "人気", "おすすめ"])):
                    parsed.append(("SEARCH_TOP", f"検索話題 ({part})"))
                elif any(k in p_clean for k in ["ニュース", "news"]):
                    parsed.append(("NEWS", f"ニュース ({part})"))
                elif any(k in p_clean for k in ["トレンド", "trend"]):
                    parsed.append(("TRENDS", f"トレンド ({part})"))
                elif "検索最新" in p_clean or (("検索" in p_clean or "キーワード" in p_clean) and any(k in p_clean for k in ["最新", "latest", "live"])):
                    parsed.append(("SEARCH_LATEST", f"検索最新 ({part})"))
                elif p_clean in ["1", "1番", "①", "01"] or any(k in p_clean for k in ["検索", "キーワード", "search", "keyword", "クエリ"]):
                    parsed.append(("SEARCH", f"検索 ({part})"))
                elif "おすすめ" in p_clean:
                    parsed.append(("HOME_FOR_YOU", f"HOMEおすすめ ({part})"))
                elif p_clean in ["2", "2番", "②", "02"]:
                    parsed.append(("URL_REPLY", f"URLリスト（リプライ） ({part})"))
                elif p_clean in ["3", "3番", "③", "03"]:
                    parsed.append(("URL_FOLLOW", f"URLリスト（フォロー） ({part})"))
                elif p_clean in ["4", "4番", "④", "04"] or any(k in p_clean for k in ["リスト", "ターゲット", "履歴", "list"]):
                    parsed.append(("LIST", f"リスト送信 ({part})"))
                elif p_clean in ["5", "5番", "⑤", "05"] or any(k in p_clean for k in ["相互フォロー", "相互", "mutual"]):
                    parsed.append(("MUTUAL", f"相互フォロー検索 ({part})"))
                else:
                    parsed.append(("SEARCH", f"検索 ({part})"))
            if not parsed:
                parsed = [("SEARCH", "検索 (デフォルト)")]
            return parsed

        # 有効化されているアクションの実行間隔・連続件数から全体の基準値を算出
        enabled_intervals_min = [cfg.get("min_interval", 300.0) for cfg in actions_cfg.values() if cfg.get("enabled")]
        enabled_intervals_max = [cfg.get("max_interval", 900.0) for cfg in actions_cfg.values() if cfg.get("enabled")]
        account_min_sec = min(enabled_intervals_min) if enabled_intervals_min else 300.0
        account_max_sec = max(enabled_intervals_max) if enabled_intervals_max else 900.0
        if account_min_sec > account_max_sec:
            account_min_sec, account_max_sec = account_max_sec, account_min_sec

        enabled_batch_min = [cfg.get("min_batch", 3) for cfg in actions_cfg.values() if cfg.get("enabled")]
        enabled_batch_max = [cfg.get("max_batch", 8) for cfg in actions_cfg.values() if cfg.get("enabled")]
        min_batch = min(enabled_batch_min) if enabled_batch_min else 3
        max_batch = max(enabled_batch_max) if enabled_batch_max else 8

        min_sec, max_sec = target_min_sec, target_max_sec
        cycle_min_sec, cycle_max_sec = account_min_sec, account_max_sec
        processed_count = 0

        acc_fixed_text_cfg_map = {
            "dm": config_mgr.load_fixed_text_settings(target_path_override=acc_target_path, action_type="dm"),
            "reply": config_mgr.load_fixed_text_settings(target_path_override=acc_target_path, action_type="reply"),
            "quote": config_mgr.load_fixed_text_settings(target_path_override=acc_target_path, action_type="quote"),
        }
        acc_dm_templates = acc_fixed_text_cfg_map["dm"].get("fixed_texts") or config_mgr.load_dm_templates(target_path_override=acc_target_path) or dm_templates
        acc_reply_templates = acc_fixed_text_cfg_map["reply"].get("fixed_texts") or config_mgr.load_reply_templates(target_path_override=acc_target_path) or reply_templates
        acc_quote_templates = acc_fixed_text_cfg_map["quote"].get("fixed_texts") or config_mgr.load_quote_templates(target_path_override=acc_target_path) or quote_templates
        acc_search_keywords_map = {
            "dm": config_mgr.load_search_keywords(target_path_override=acc_target_path, action_type="dm"),
            "reply": config_mgr.load_search_keywords(target_path_override=acc_target_path, action_type="reply"),
            "quote": config_mgr.load_search_keywords(target_path_override=acc_target_path, action_type="quote"),
            "default": config_mgr.load_search_keywords(target_path_override=acc_target_path) or search_keywords,
        }
        acc_reply_urls_map = {
            "dm": config_mgr.load_reply_urls(target_path_override=acc_target_path, action_type="dm"),
            "reply": config_mgr.load_reply_urls(target_path_override=acc_target_path, action_type="reply"),
            "quote": config_mgr.load_reply_urls(target_path_override=acc_target_path, action_type="quote"),
            "default": config_mgr.load_reply_urls(target_path_override=acc_target_path) or reply_urls,
        }
        acc_follow_urls_map = {
            "dm": config_mgr.load_follow_urls(target_path_override=acc_target_path, action_type="dm"),
            "reply": config_mgr.load_follow_urls(target_path_override=acc_target_path, action_type="reply"),
            "quote": config_mgr.load_follow_urls(target_path_override=acc_target_path, action_type="quote"),
            "default": config_mgr.load_follow_urls(target_path_override=acc_target_path) or follow_urls,
        }
        acc_dm_prompt_cfg = config_mgr.load_ai_prompt_config(target_path_override=acc_target_path, legacy_extra_prompt=ai_prompt_extra, action_type="dm")
        acc_reply_prompt_cfg = config_mgr.load_ai_prompt_config(target_path_override=acc_target_path, legacy_extra_prompt=ai_prompt_extra, action_type="reply")
        acc_quote_prompt_cfg = config_mgr.load_ai_prompt_config(target_path_override=acc_target_path, legacy_extra_prompt=ai_prompt_extra, action_type="quote")
        acc_prompt_setting = str(acc_reply_prompt_cfg.get("instruction") or "").strip()

        def _sync_acc_excel_fingerprint() -> str:
            try:
                cur_fp = config_mgr.compute_account_excel_fingerprint(clean_account_id, target_path_override=acc_target_path)
                if cur_fp:
                    db_mgr.set_meta("excel_fingerprint", cur_fp)
                return cur_fp
            except Exception:
                return ""

        acc_excel_fp = config_mgr.compute_account_excel_fingerprint(clean_account_id, target_path_override=acc_target_path)
        prev_acc_excel_fp = db_mgr.get_meta("excel_fingerprint", "")
        if acc_excel_fp and prev_acc_excel_fp != acc_excel_fp:
            if prev_acc_excel_fp:
                log(f"🔄 【最新Excel再読込】@{clean_account_id} のExcel変更（行・ログの削除・切り抜き・移動等）を検知したため、前回の残ターゲット・リプライ親ホップ・再開位置を引き継がずリセットします。")
            account_resume_state.pop(clean_account_id, None)
            account_mode_progress.pop(clean_account_id, None)
            db_mgr.clear_url_reply_hop_state()
            db_mgr.set_meta("excel_fingerprint", acc_excel_fp)
        try:
            db_mgr.prune_cursor_meta_against_excel(
                keywords_by_kind=acc_search_keywords_map,
                reply_urls_by_kind=acc_reply_urls_map,
                follow_urls_by_kind=acc_follow_urls_map,
            )
        except Exception:
            pass

        tf_mode = _init_bundle["tf_mode"]
        tf_target_cond = _init_bundle["tf_target_cond"]
        tf_exclude_cond = _init_bundle["tf_exclude_cond"]
        tf_ng_words = _init_bundle["tf_ng_words"]
        tf_fetch_profile = _init_bundle["tf_fetch_profile"]
        tf_strict_no_fallback = _init_bundle["tf_strict_no_fallback"]
        active_filter_signature = _init_bundle["tf_signature"]

        skip_retry_enabled = _init_bundle["skip_retry_enabled"]
        skip_retry_count = _init_bundle["skip_retry_count"]
        eff_same_ai_attempts = _init_bundle["eff_same_ai_attempts"]
        skip_wait_min_min = _init_bundle["skip_wait_min_min"]
        skip_wait_max_min = _init_bundle["skip_wait_max_min"]
        record_db_on_skip = _init_bundle["record_db_on_skip"]
        ai_output_ng_check_enabled = _init_bundle["ai_output_ng_check_enabled"]
        eff_ai_output_ng_words = _init_bundle["eff_ai_output_ng_words"]

        sg_rate_limit_stop = _init_bundle["sg_rate_limit_stop"]
        sg_cooldown_hours = _init_bundle["sg_cooldown_hours"]
        sg_organic_browsing = _init_bundle["sg_organic_browsing"]
        sg_duplicate_guard = _init_bundle["sg_duplicate_guard"]
        cur_action_memo = str(_init_bundle.get("memo", "") or "")
        cur_fixed_daily_max = int(_init_bundle.get("fixed_daily_max", 0) or 0)
        cur_ai_daily_max = int(_init_bundle.get("ai_daily_max", 0) or 0)

        def match_fast_ng_word(*texts) -> str:
            if not tf_ng_words:
                return ""
            joined = "\n".join(str(t or "") for t in texts if t).lower()
            if not joined:
                return ""
            for w in tf_ng_words:
                if w and w.lower() in joined:
                    return w
            return ""

        tf_mode_label_map = {
            "off": "0=OFF (選別なし)",
            "filter_and_run": "1=判定して実行 (合格者のみ送信・反応)",
            "extract_only": "2=合格者抽出のみ (送信せずターゲット履歴に保存)",
        }

        log(f"\n{'='*58}")
        log(f"🚀 アカウント [{account_id}] ({acc_idx}/{total_acc_count}件目) のスロット{active_slot}セッションを開始します")
        log(f"   📂 ターゲット/設定ファイル: {os.path.basename(acc_target_path)} (個別動作設定シート適用)")
        log(f"   ⏰ 稼働時間帯(投稿時間): {active_hours_spec or '24時間 (終日稼働)'}")
        _bm_label_map = {
            "2": "2=安全軽量 (タイムライン画像・動画のみ遮断 / フォント・UI維持・推奨)",
            "1": "1=全遮断 (画像・動画・フォント全ブロック / 超高速)",
            "0": "0=通常読込 (すべて読込)",
        }
        log(f"   ⚡ 通信軽量化・ブロック方式: {_bm_label_map.get(str(block_media), str(block_media))}" + (" | 🪶 低スペ超軽量モード: ON" if low_spec_mode else ""))
        log(f"   スクロール上限: {scroll_limit}回 / 読み込みターゲット件数上限: {target_read_limit}件 / URLリプライ巡回上限: {'全件' if reply_url_loop_limit == 0 else str(reply_url_loop_limit) + '件'} / 親ホップ上限: {reply_parent_hop_limit}回")
        log(f"   AIエンジン: {ai_engine}" + (f" (固定モデル: {ai_model})" if ai_model else " (モデル: 既定自動)") + (f" | フォールバック: {ai_fallback_models}" if ai_fallback_models else " | フォールバック: 自動切替ON"))
        log(f"   AI専用ウィンドウ連携: {'ON (専用ウィンドウ起動・連携)' if ai_dedicated_window else 'OFF (API直接生成)'}")
        log(f"   📋 アクション個別設定 ({'DM / リプライ / 引用リツイート シート準拠' if has_split_action_sheets else '「動作設定」シート準拠'}):")
        action_label_map = {
            "dm": "命令実行 DM",
            "like": "命令実行 いいね",
            "follow": "命令実行 フォロー",
            "reply": "命令実行 リプライ",
            "quote": "命令実行 引用リツイート",
            "reply_ai": "リプライAI生成",
            "quote_ai": "引用リツイートAI生成",
        }
        active_action_jobs = []
        for act_key in ["dm", "reply", "reply_ai", "quote", "quote_ai", "follow", "like"]:
            a_cfg = actions_cfg.get(act_key, {})
            if a_cfg.get("enabled"):
                act_mode_str = a_cfg.get("mode") or target_mode or "検索"
                act_title = action_label_map.get(act_key, act_key.upper())
                active_action_jobs.append((act_key, act_title, a_cfg))
                ai_flag_lbl = 'ON' if (a_cfg.get('ai_gen') or act_key.endswith('_ai')) else 'OFF'
                like_flag_lbl = 'ON' if a_cfg.get('like_enabled') else 'OFF'
                follow_flag_lbl = 'ON' if a_cfg.get('follow_enabled') else 'OFF'
                log(f"      ・{act_title}: モード=[{act_mode_str}], 間隔={a_cfg.get('min_interval', 0):.0f}〜{a_cfg.get('max_interval', 0):.0f}秒, 連続={a_cfg.get('min_batch', 1)}〜{a_cfg.get('max_batch', 1)}件, AI生成={ai_flag_lbl}, いいね={like_flag_lbl}, フォロー={follow_flag_lbl}")
        if not active_action_jobs:
            extract_dom = ""
            for dk in ("dm", "reply", "quote"):
                if dk in per_action_cfg and normalize_target_filter_mode((per_action_cfg[dk].get("target_filter") or {}).get("mode", "off")) == "extract_only":
                    extract_dom = dk
                    break
            if tf_mode == "extract_only" or extract_dom:
                ext_b = _resolve_domain_bundle(extract_dom)
                extract_goal = max(1, int(ext_b["target_read_limit"] or 10))
                active_action_jobs = [(
                    extract_dom or "dm",
                    "合格者抽出 (送信なし)",
                    {
                        "enabled": True,
                        "mode": ext_b["target_mode"] or "検索",
                        "min_interval": 300.0,
                        "max_interval": 900.0,
                        "min_batch": extract_goal,
                        "max_batch": extract_goal,
                        "ai_gen": False,
                        "like_enabled": False,
                        "follow_enabled": False,
                    },
                )]
        if dm_incoming_cfg.get("enabled"):
            log(f"      ・受信DM自動返信: ON (AI生成={'ON' if dm_incoming_cfg.get('ai_gen') else 'OFF'} / 1回上限={dm_incoming_cfg.get('max_per_run', 3)}件 / 固定1日上限={dm_incoming_cfg.get('fixed_daily_max', 0) or '無制限'} / AI1日上限={dm_incoming_cfg.get('ai_daily_max', 0) or '無制限'})")
        if reply_incoming_cfg.get("enabled"):
            log(f"      ・受信リプ自動返信: ON (AI生成={'ON' if reply_incoming_cfg.get('ai_gen') else 'OFF'} / 1回上限={reply_incoming_cfg.get('max_per_run', 3)}件 / 固定1日上限={reply_incoming_cfg.get('fixed_daily_max', 0) or '無制限'} / AI1日上限={reply_incoming_cfg.get('ai_daily_max', 0) or '無制限'})")
        if not active_action_jobs and not dm_incoming_cfg.get("enabled") and not reply_incoming_cfg.get("enabled"):
            log("      ・⚠️ 有効なアクションがありません（すべてOFF設定）")
        account_auto_delete_cfg = acc_settings.get("auto_delete", {}) or {}
        auto_delete_cfg = account_auto_delete_cfg
        try:
            db_mgr.sync_pending_auto_delete_schedules(account_auto_delete_cfg)
        except Exception:
            pass
        auto_del_labels = [
            ("follow", "FOLLOW", "フォロー解除"),
            ("like", "LIKE", "いいね解除"),
            ("reply", "REPLY", "リプライ削除"),
            ("quote", "QUOTE", "引用RT削除"),
        ]
        enabled_del_summaries = []
        for d_key, d_act, d_lbl in auto_del_labels:
            dc = auto_delete_cfg.get(d_key) or {}
            if dc.get("enabled"):
                u_lbl = dc.get("unit", "分")
                m_lim = int(dc.get("max_per_run", 10) or 0)
                lim_str = "全件" if m_lim == 0 else f"最大{m_lim}件/回"
                pend_cnt = db_mgr.count_pending_auto_deletes(d_act)
                enabled_del_summaries.append(
                    f"{d_lbl}({dc.get('min_delay', 0):g}〜{dc.get('max_delay', 0):g}{u_lbl}/{lim_str}/待機:{pend_cnt}件)"
                )
        if enabled_del_summaries:
            log(f"      ・自動削除・解除: {' | '.join(enabled_del_summaries)}")
            try:
                pend_del_rows = db_mgr.fetch_pending_auto_delete_summary(limit=3)
                if pend_del_rows:
                    now_dl = time.time()
                    del_previews = []
                    for dr in pend_del_rows:
                        rem_d = float(dr.get("scheduled_delete_at") or 0.0) - now_dl
                        rem_txt = "期限到来(即削除)" if rem_d <= 0 else f"あと{int(round(rem_d))}秒"
                        t_disp = dr.get("own_post_url") or dr.get("target_url") or f"@{dr.get('target_screen_name', '')}"
                        del_previews.append(f"[{dr.get('action_type','')}] {t_disp} ({rem_txt})")
                    log(f"      ・🧹 引継ぎ中の削除待機対象(直近{len(pend_del_rows)}件): " + " / ".join(del_previews))
            except Exception:
                pass
        else:
            log("      ・自動削除・解除: すべてOFF")
        log(f"      ・DMパスコード: {'登録済み (暗号化DM自動認証有効)' if dm_passcode else '⚠️ 未登録'}")
        log(f"      ・ターゲット自動選別: {tf_mode_label_map.get(tf_mode, tf_mode)}" + (f" (NGワード:{len(tf_ng_words)}個 / プロフ+直近10件:{'ON' if tf_fetch_profile else 'OFF'} / 誤爆防止:{'ON' if tf_strict_no_fallback else 'OFF'})" if tf_mode != "off" else ""))
        log(f"      ・アカウント次回周回待機: {account_min_sec:.0f}秒 〜 {account_max_sec:.0f}秒")
        log(f"      ・ターゲット間ランダム待機: {target_min_sec:.0f}秒 〜 {target_max_sec:.0f}秒")
        _eff_wu_lbl = {
            "always": "起動時ON＋待機中ON",
            "startup_only": "起動時ON＋待機中OFF",
            "wait_only": "起動時OFF＋待機中ON",
            "migration": "移行直後のみ",
            "off": "起動時OFF＋待機中OFF",
        }.get(eff_warmup_mode, eff_warmup_mode)
        _ad_src = []
        if _sb_override is not None: _ad_src.append("画面表示")
        if _sg_override is not None: _ad_src.append("同時稼働ガード")
        if _st_override is not None: _ad_src.append("ステルス環境整合")
        if _wu_override in ("always", "startup_only", "wait_only", "migration", "off"): _ad_src.append("ウォームアップ")
        _ad_tag = "Excel個別設定" if (len(_ad_src) == 4) else (f"Excel設定: {', '.join(_ad_src)}" if _ad_src else "GUI既定値")
        log(f"      ・検知・ログアウト対策 ({_ad_tag}): 画面表示={'OFF(非表示)' if eff_headless_mode else 'ON(表示)'} / 同時稼働ガード={'ON' if eff_simultaneous_guard else 'OFF'} / ステルス環境整合={'ON' if eff_stealth_env_guard else 'OFF'} / ウォームアップ={_eff_wu_lbl}")
        skip_retry_lbl = f"1=ON (最大{skip_retry_count}回)" if skip_retry_enabled else "0=OFF (1回でスキップ)"
        skip_wait_lbl = "待機なし (0分)" if (skip_wait_min_min <= 0.0 and skip_wait_max_min <= 0.0) else f"{skip_wait_min_min:g}〜{skip_wait_max_min:g}分"
        ai_ng_lbl = f"1=ON ({len(eff_ai_output_ng_words)}語)" if ai_output_ng_check_enabled else "0=OFF"
        log(f"      ・AI生成/スキップ時設定: 同一AI再試行={skip_retry_lbl} / スキップ時待機={skip_wait_lbl} / スキップ時DB登録={'1=ON' if record_db_on_skip else '0=OFF'} / AI出力NG語句={ai_ng_lbl}")
        sg_stop_lbl = f"1=ON ({'当日停止' if sg_cooldown_hours <= 0.0 else f'{sg_cooldown_hours:g}時間待機'})" if sg_rate_limit_stop else "0=OFF"
        sb_chk_lbl = f"1=ON (検知時{eff_sb_cooldown_days:g}日放置)" if eff_sb_check_enabled else "0=OFF"
        log(f"      ・高度凍結回避ガード: 制限即停止={sg_stop_lbl} / 人間寄り道行動={'1=ON' if sg_organic_browsing else '0=OFF'} / 文面重複回避={'1=ON' if sg_duplicate_guard else '0=OFF'} / シャドウバン監視={sb_chk_lbl}")
        if delete_only_mode:
            log("      ・🧹 [起動モード] 自動削除・解除 期限到来のため削除処理のみ先行実行します")
        log(f"{'='*58}")

        # ★ 起動時の待機なし＆周回時個別待機制御（1窓スケジューラ時は待機完了後に呼ばれるためスキップ可 / 複数窓時は自動削除期限も考慮）
        if not skip_interval_wait and not delete_only_mode:
            while clean_account_id in account_ready_times:
                sync_wait_reset_from_disk(base_dir, account_ready_times=account_ready_times)
                ready_at = float(account_ready_times.get(clean_account_id) or 0.0)
                now_mw = time.time()
                if ready_at <= now_mw:
                    log(f"✅ アカウント [{clean_account_id}] の設定実行間隔（{account_min_sec:.0f}秒 〜 {account_max_sec:.0f}秒）は既に経過しています。待ち時間0秒で直ちにブラウザを起動します！")
                    break
                eff_ready_mw, is_del_due_early = compute_effective_ready_at(ready_at, auto_delete_cfg, db_mgr, now_ts=now_mw)
                remaining_wait = eff_ready_mw - now_mw
                if remaining_wait > 0:
                    ctx_mw = f"第{cycle_count}周回 自動削除期限待機" if is_del_due_early else f"第{cycle_count}周回 個別実行間隔"
                    was_reset = wait_for_account_interval(
                        clean_account_id, remaining_wait, account_min_sec, account_max_sec, base_dir, ctx_mw, account_ready_times=account_ready_times
                    )
                    if was_reset:
                        break
                if is_del_due_early and (clean_account_id in account_ready_times) and float(account_ready_times.get(clean_account_id) or 0.0) > time.time():
                    log(f"🧹 [複数窓・自動削除先行起動] @{clean_account_id} の通常実行待機中に自動削除期限が到来したため、削除のみ先行実行します...")
                    process_single_account(
                        acc,
                        acc_idx,
                        total_acc_count,
                        active_slot=active_slot,
                        slot_semaphore=slot_semaphore,
                        skip_interval_wait=True,
                        delete_only_mode=True,
                        has_other_sooner_fn=has_other_sooner_fn,
                    )
                    continue
                break
            if clean_account_id not in account_ready_times:
                log(f"⚡ アカウント [{clean_account_id}] を待ち時間なしで直ちに起動します（初回または待機リセット直後）")

        # 複数窓並列モードの場合、セマフォで最大Nブラウザに制御
        acquired_semaphore = False
        if slot_semaphore is not None:
            acquired_semaphore = acquire_slot_with_abort(slot_semaphore, clean_account_id, active_slot, reason_label="初回起動")

        with cycle_executed_lock:
            cycle_executed_count += 1

        profile_dir = os.path.join(base_dir, "browser_profiles", sanitize_filename(clean_account_id))
        browser_channel = get_acc_val(acc, ["ブラウザ", "使用ブラウザ", "browser", "channel"], "").strip().lower()
        browser_ctrl = XBrowserController(
            headless=eff_headless_mode,
            user_data_dir=profile_dir,
            base_dir=base_dir,
            block_media=block_media,
            preferred_channel=browser_channel,
            low_spec_mode=low_spec_mode,
            auto_cache_cleanup=True,
            stealth_mode=eff_stealth_env_guard,
            simultaneous_guard=eff_simultaneous_guard,
            account_id=clean_account_id,
            organic_browsing_enabled=sg_organic_browsing,
        )
        session_failed = False
        yield_override_wait_sec = 0.0
        yielded_for_other_account = False

        def trigger_rate_limit_abort_if_needed(st_code: str = "", detail: str = "", context_label: str = ""):
            is_rl = (str(st_code or "").upper() == "RATE_LIMITED") or bool(getattr(browser_ctrl, "rate_limit_detected", False))
            if not is_rl:
                return
            rl_reason = str(detail or getattr(browser_ctrl, "rate_limit_reason", "") or st_code or "レート制限・警告検知").strip()
            pause_hrs = _compute_rate_limit_pause_hours(sg_cooldown_hours)
            stop_mode_lbl = "当日停止" if sg_cooldown_hours <= 0.0 else f"{sg_cooldown_hours:g}時間待機"
            ctx_tag = f"[{context_label}] " if context_label else ""
            try:
                browser_ctrl.capture_error_screenshot("rate_limit_abort", clean_account_id)
            except Exception:
                pass
            res_h = health_mgr.record_failure(
                clean_account_id,
                reason=f"レート制限警告検知: {rl_reason[:80]}",
                pause_hours=pause_hrs,
                immediate_pause=sg_rate_limit_stop,
                threshold=1 if sg_rate_limit_stop else 3,
            )
            if sg_rate_limit_stop:
                log(f"🛑 【レート制限・警告即座停止発動】{ctx_tag}@{clean_account_id} で「{rl_reason}」を検知したため即座に作業を中断し、{stop_mode_lbl} (約{pause_hrs:.1f}時間休止) へ自動退避します。")
                raise RateLimitCooldownAbort(f"{ctx_tag}{rl_reason}")
            else:
                log(f"⚠️ 【レート制限・警告検知(即停止OFF)】{ctx_tag}@{clean_account_id}: {rl_reason} (設定: 即停止0=OFFのため継続 / 連続失敗:{res_h.get('consecutive_failures', 1)}回)")
                try:
                    browser_ctrl.reset_rate_limit_flag()
                except Exception:
                    pass

        try:
            try:
                browser_ctrl.start()
            except RuntimeError as start_err:
                err_s = str(start_err)
                if err_s.startswith("SIMULTANEOUS_GUARD_BLOCKED:"):
                    reason_msg = err_s.split(":", 1)[1].strip()
                    log(f"🔒 【同時稼働ガード】アカウント [{account_id}] は衝突防止のため今回の起動を安全スキップします ({reason_msg})")
                    return min_sec, max_sec
                raise
            browser_ctrl.reset_rate_limit_flag()
            browser_ctrl.current_account_id = clean_account_id
            if dm_passcode:
                browser_ctrl.current_passcode = dm_passcode
            
            # ログイン (Cookie優先・パスコード自動対応)
            login_success = browser_ctrl.login(account_id=clean_account_id, auth_token=auth_token, password=password, passcode=dm_passcode)
            if not login_success:
                session_failed = True
                browser_ctrl.capture_error_screenshot("login_failed", clean_account_id)
                fail_reason = getattr(browser_ctrl, "last_login_failure_reason", "") or "ログイン認証失敗"
                is_crit = bool(getattr(browser_ctrl, "last_login_failure_critical", False))
                res_h = health_mgr.record_failure(
                    clean_account_id,
                    reason=fail_reason,
                    pause_hours=24.0 if is_crit else 2.0,
                    immediate_pause=is_crit,
                    threshold=2,
                )
                if res_h.get("paused_until", 0) > time.time():
                    log(f"⛔ 【自動休止(サーキットブレーカー)】アカウント [{account_id}] を自動一時休止しました (連続失敗: {res_h.get('consecutive_failures', 1)}回 / 理由: {fail_reason})")
                log(f"❌ アカウント [{account_id}] のログインに失敗したため、次のアカウントへ移ります。")
                browser_ctrl.close()
                return min_sec, max_sec

            # 起動時ウォームアップ（移行直後の初回慣らし運転 / 毎回起動時の軽量閲覧）
            if not delete_only_mode:
                browser_ctrl.perform_startup_warmup(
                    warmup_mode=eff_warmup_mode,
                    account_id=clean_account_id,
                    stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                    logger=log,
                )

            # アカウントログイン直後の一時停止チェック (アカウント編集したい場合に対応)
            check_pause_state(f"アカウント @{account_id} ログイン直後")

            # --- ★ シャドウバンチェック（https://shadowbanradar.com/ja）＆自動復旧処理 ---
            shadowban_dm_only_mode = False

            def _apply_shadowban_dm_only_mode():
                nonlocal active_action_jobs, shadowban_dm_only_mode
                shadowban_dm_only_mode = True
                dm_only_jobs = []
                for ak_j, at_j, ac_j in active_action_jobs:
                    if ak_j == "dm":
                        safe_dm_cfg = dict(ac_j or {})
                        safe_dm_cfg["like_enabled"] = False
                        safe_dm_cfg["follow_enabled"] = False
                        dm_only_jobs.append((ak_j, at_j, safe_dm_cfg))
                active_action_jobs = dm_only_jobs

            cur_sb_in_cd, cur_sb_info = health_mgr.get_shadowban_state(
                clean_account_id,
                cooldown_days_override=eff_sb_cooldown_days,
            )
            if cur_sb_in_cd:
                rem_txt = _format_days_hours(float(cur_sb_info.get("remaining_sec") or 0.0))
                if dm_mode_is_on:
                    _apply_shadowban_dm_only_mode()
                    log(f"🛡️ [シャドウバン放置期間中・DM継続] @{clean_account_id} は復旧待機中のためリプライ・いいね・フォロー（＆連動いいね/フォロー）を停止し、DMのみ継続します（残り約{rem_txt}）。")
                else:
                    log(f"🛡️ [シャドウバン放置期間中] @{clean_account_id} は復旧待機中のため停止して終了します（残り約{rem_txt}）。")
                    browser_ctrl.close()
                    return min_sec, max_sec
            elif eff_sb_check_enabled and not delete_only_mode:
                if cur_sb_info.get("shadowban_active"):
                    log(f"⏰ [シャドウバン放置期間満了] @{clean_account_id} の放置期間（{eff_sb_cooldown_days:g}日）が経過したため、https://shadowbanradar.com/ja で再チェックします...")
                else:
                    log(f"🔍 [シャドウバンチェック] https://shadowbanradar.com/ja で @{clean_account_id} を検査しています...")

                sb_res = browser_ctrl.check_shadowban_radar(
                    clean_account_id,
                    timeout_sec=60.0,
                    stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                )
                sb_status = str(sb_res.get("status") or "ERROR").upper()
                sb_details = str(sb_res.get("details") or "").strip()

                if sb_status == "CLEAN":
                    if cur_sb_info.get("shadowban_active"):
                        health_mgr.clear_shadowban_state(clean_account_id)
                        log(f"✅ [シャドウバン解除確認] @{clean_account_id} は制限なしと判定されました！リプライ・いいね・フォローを再開します。")
                    else:
                        log(f"✅ [シャドウバンチェック正常] @{clean_account_id} はシャドウバン未検出です。")
                elif sb_status == "SHADOWBANNED":
                    log(f"🚨 【シャドウバン検知】@{clean_account_id} でシャドウバンが検出されました ({sb_details})！")
                    log("   ⛔ まずリプライ・いいね・フォロー（および引用RT）を停止し、既存ポスト／リプライの全削除を実行します...")
                    _apply_shadowban_dm_only_mode()

                    del_all_res = browser_ctrl.delete_all_posts_and_replies(
                        clean_account_id,
                        stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                        pause_checker=lambda: check_pause_state("シャドウバン全削除中", browser_ctrl),
                        logger=log,
                    )
                    total_wiped = int(del_all_res.get("deleted_count", 0)) + int(del_all_res.get("deleted_reposts", 0))

                    raw_appeal = str(
                        (acc_settings.get("safety_guard") or {}).get("shadowban_appeal_text")
                        or _init_bundle.get("sg_shadowban_appeal")
                        or ""
                    ).strip()
                    if raw_appeal:
                        appeal_post_text = (
                            raw_appeal
                            .replace("{account_id}", clean_account_id)
                            .replace("{アカウントID}", clean_account_id)
                            .replace("{アカウントid}", clean_account_id)
                            .replace("{id}", clean_account_id)
                            .replace("{name}", clean_account_id)
                        )
                    else:
                        appeal_post_text = (
                            "@michaelo\n"
                            "　\n"
                            "@Safety\n"
                            "　\n"
                            "@support\n\n"
                            f"Please review @{clean_account_id} .My posts don't appear in search results, and my replies are hidden. I've deleted all potentially violating content. Please review my account and restore its visibility, including posts, replies, and timeline."
                        )
                    log(f"📝 [シャドウバン復旧要請ポスト投稿] @{clean_account_id} の解除要請ポストを投稿します...")
                    appeal_st, appeal_det = browser_ctrl.publish_post(appeal_post_text)
                    if appeal_st == "SUCCESS":
                        log(f"   ✅ 復旧要請ポストを投稿しました（{appeal_det}）")
                    else:
                        log(f"   ⚠️ 復旧要請ポスト結果: {appeal_st} ({appeal_det})")

                    health_mgr.set_shadowban_cooldown(
                        clean_account_id,
                        cooldown_days=eff_sb_cooldown_days,
                        detected_summary=sb_details,
                        appeal_posted=(appeal_st == "SUCCESS"),
                        deleted_count=total_wiped,
                    )

                    if (dm_mode_is_on and (active_action_jobs or dm_incoming_cfg.get("enabled"))):
                        log(f"📩 [DMモードON・停止せず継続] @{clean_account_id} のリプライ・いいね・フォローは {eff_sb_cooldown_days:g}日間停止し、このままDMのみ送信します！")
                    else:
                        log(f"🛌 [シャドウバン放置開始] @{clean_account_id} は既存ポスト/リプライ全削除＆要請ポスト投稿を完了し、{eff_sb_cooldown_days:g}日間停止・放置します（DMモードOFF）。")
                        browser_ctrl.close()
                        return min_sec, max_sec
                else:
                    log(f"⚠️ [シャドウバンチェック保留] @{clean_account_id}: {sb_details or 'サイト確認エラー'}（誤削除防止のため今回は通常動作へ進みます）")

            def _format_delay_human(delay_sec: float) -> str:
                sec = max(0, int(round(delay_sec)))
                if sec < 60:
                    return f"約{sec}秒後"
                mins = sec // 60
                if sec < 3600:
                    return f"約{mins}分 ({sec}秒) 後"
                hrs = mins // 60
                rem_m = mins % 60
                return f"約{mins}分 ({hrs}時間{rem_m}分 / {sec}秒) 後"

            def enqueue_delete_if_applicable(act_type: str, target_screen_name: str, target_url: str = "", own_post_url: str = "", snippet: str = ""):
                act_u = str(act_type or "").upper()
                cfg_key = {"FOLLOW": "follow", "LIKE": "like", "REPLY": "reply", "QUOTE": "quote"}.get(act_u)
                if not cfg_key:
                    return None
                d_cfg = auto_delete_cfg.get(cfg_key) or {}
                if not d_cfg.get("enabled"):
                    return None
                try:
                    q_info = db_mgr.enqueue_auto_delete(
                        action_type=act_u,
                        target_screen_name=target_screen_name,
                        account_id=account_id,
                        min_seconds=float(d_cfg.get("min_seconds", 0.0)),
                        max_seconds=float(d_cfg.get("max_seconds", 0.0)),
                        target_url=target_url,
                        own_post_url=own_post_url,
                        snippet=snippet,
                    )
                    if q_info:
                        act_jp = {"FOLLOW": "フォロー解除", "LIKE": "いいね解除", "REPLY": "リプライ削除", "QUOTE": "引用RT削除"}.get(act_u, act_u)
                        exec_dt_str = datetime.fromtimestamp(q_info.get("executed_at", time.time())).strftime("%Y/%m/%d %H:%M:%S")
                        sched_dt_str = datetime.fromtimestamp(q_info["scheduled_delete_at"]).strftime("%Y/%m/%d %H:%M:%S")
                        delay_label = _format_delay_human(q_info["delay_seconds"])
                        target_ref = q_info.get("own_post_url") or q_info.get("target_url") or f"@{q_info['target_screen_name']}"
                        log(f"   🕒 [自動削除予定/{act_jp}] @{q_info['target_screen_name']} | 実行: {exec_dt_str} → 削除予定: {sched_dt_str} ({delay_label}) | 対象: {target_ref}")
                        db_mgr.mark_history_auto_delete_scheduled(
                            act_u,
                            q_info["target_key"],
                            q_info["scheduled_delete_at"],
                            is_unlink=(act_u in ("FOLLOW", "LIKE")),
                        )
                    return q_info
                except Exception as q_err:
                    log(f"   ⚠️ [自動削除予約通知/{act_type}] 予約登録エラー: {q_err}")
                    return None

            def process_due_auto_deletes(stage_label: str = "") -> int:
                handled = 0
                del_specs = [
                    ("follow", "FOLLOW", "フォロー解除", "[自動解除済]"),
                    ("like", "LIKE", "いいね解除", "[自動解除済]"),
                    ("reply", "REPLY", "リプライ削除", "[自動削除済]"),
                    ("quote", "QUOTE", "引用RT削除", "[自動削除済]"),
                ]
                for d_key, db_act, del_lbl, hist_tag in del_specs:
                    if shadowban_dm_only_mode and d_key in ("reply", "quote"):
                        continue
                    d_cfg = account_auto_delete_cfg.get(d_key) or {}
                    if not d_cfg.get("enabled"):
                        continue
                    max_run = max(0, int(d_cfg.get("max_per_run", 10) or 0))
                    due_tasks = db_mgr.get_due_auto_delete_tasks(action_type=db_act, now_ts=time.time(), limit=max_run)
                    if not due_tasks:
                        continue
                    log(f"🧹 [自動{del_lbl}] {stage_label}: 期限到来 {len(due_tasks)}件の処理を開始します...")
                    for task_idx, task in enumerate(due_tasks, start=1):
                        check_pause_state(f"自動{del_lbl} ({task_idx}/{len(due_tasks)}) 実行前", browser_ctrl)
                        t_name = task.get("target_screen_name") or ""
                        t_url = task.get("target_url") or ""
                        own_u = task.get("own_post_url") or ""
                        snip = task.get("snippet") or ""
                        try:
                            if db_act == "FOLLOW":
                                d_st, d_det = browser_ctrl.unfollow_user(t_name)
                            elif db_act == "LIKE":
                                d_st, d_det = browser_ctrl.unlike_post(t_name, tweet_url=t_url)
                            else:
                                d_st, d_det = browser_ctrl.delete_reply_or_quote(
                                    db_act,
                                    clean_account_id,
                                    own_post_url=own_u,
                                    target_url=t_url,
                                    snippet=snip,
                                )
                        except Exception as del_err:
                            d_st, d_det = "FAILED", f"例外: {del_err}"

                        db_mgr.mark_auto_delete_result(task["id"], d_st, error_msg=d_det, retry_delay_sec=180.0)
                        if d_st in ("DELETED", "ALREADY_REMOVED"):
                            db_mgr.mark_history_auto_deleted(db_act, task["target_key"], tag=hist_tag)
                            if db_act in ("REPLY", "QUOTE"):
                                try:
                                    config_mgr.update_sent_log_deleted_at(
                                        target_path_override=acc_target_path,
                                        action_type=db_act,
                                        target_id=t_name,
                                        target_url=t_url,
                                        own_post_url=own_u,
                                    )
                                    _sync_acc_excel_fingerprint()
                                except Exception:
                                    pass
                            handled += 1
                            target_desc = own_u or t_url or f"@{t_name}"
                            log(f"   ✅ [自動{del_lbl} {d_st}] {target_desc} ({d_det}) [重複防止DBは維持]")
                        else:
                            log(f"   ⚠️ [自動{del_lbl}保留] @{t_name} ({d_det}) → 次回以降に安全リトライ")
                        if task_idx < len(due_tasks):
                            time.sleep(random.uniform(1.2, 2.5))
                return handled

            # ログイン直後に期限到来済みの自動削除・解除を実行
            process_due_auto_deletes("ログイン直後")

            if delete_only_mode:
                log("🧹 [自動削除専用セッション] 削除処理のみ完了したため、通常アクションをスキップして終了します。")
                health_mgr.record_success(clean_account_id)
                return min_sec, max_sec

            # AIアクションが有効な場合、専用ウィンドウ連携ONまたはWeb AIエンジン/URL指定時は即座に専用ウィンドウを起動・遷移しておく
            first_ai_init_spec = None
            for ak_chk, _, ac_chk in active_action_jobs:
                dom_b = _resolve_domain_bundle(_action_domain_for_key(ak_chk))
                needs_ai_dom = bool(ac_chk.get("ai_gen") or ak_chk.endswith("_ai") or dom_b["tf_mode"] != "off")
                eng_chk = dom_b["ai_engine"]
                if needs_ai_dom and eng_chk and str(eng_chk).strip().lower() not in ["none", "off", "無効"]:
                    first_ai_init_spec = dom_b
                    break
            if first_ai_init_spec is not None:
                try:
                    from ai_generator import AIGenerator, AIDedicatedWindowManager
                    if AIGenerator.should_launch_ai_window(first_ai_init_spec["ai_engine"], first_ai_init_spec["ai_api_key"], first_ai_init_spec["ai_dedicated_window"]):
                        eff_eng, eff_url = AIGenerator.resolve_engine_and_url(first_ai_init_spec["ai_engine"], first_ai_init_spec["ai_api_key"])
                        log(f"🪟 [AI専用ウィンドウ] AI生成専用ブラウザウィンドウを起動・準備しています (エンジン: {eff_eng}" + (f" / URL: {eff_url}" if eff_url else "") + ")...")
                        AIDedicatedWindowManager.get_or_create_ai_page(
                            browser_ctrl.playwright,
                            headless=eff_headless_mode,
                            base_dir=base_dir,
                            initial_engine=first_ai_init_spec["ai_engine"],
                            has_api_key=AIGenerator.has_api_key(first_ai_init_spec["ai_engine"], first_ai_init_spec["ai_api_key"]),
                            slot_id=active_slot,
                            connection_url=first_ai_init_spec["ai_api_key"]
                        )
                except Exception as ai_win_e:
                    log(f"   ⚠️ AI専用ウィンドウ先行起動通知: {ai_win_e}")

            # --- モード別ターゲット収集 (アクションDB単位のキャッシュあり) ---
            mode_targets_cache = {}
            session_ai_override = {"engine": ai_engine, "model": ai_model}
            def _promote_session_ai_if_switched(used_lbl: str, context_tag: str = ""):
                try:
                    raw_used = str(used_lbl or "").strip()
                    if not raw_used or raw_used in ("error", "none"):
                        return
                    cur_spec_eng, cur_spec_mod, cur_spec_ov = AIGenerator.parse_engine_list(
                        session_ai_override["engine"], session_ai_override["model"]
                    )[0]
                    cur_prim_norm, _ = AIGenerator.resolve_engine_and_url(cur_spec_eng, cur_spec_ov or ai_api_key)
                    if "(" in raw_used and raw_used.endswith(")"):
                        u_eng_part = raw_used.split("(", 1)[0].strip()
                        u_mod_part = raw_used.split("(", 1)[1][:-1].strip()
                    else:
                        u_eng_part = raw_used
                        u_mod_part = ""
                    u_norm, _ = AIGenerator.resolve_engine_and_url(u_eng_part, ai_api_key)
                    if u_norm and cur_prim_norm and u_norm != cur_prim_norm:
                        prev_disp = f"{cur_prim_norm} ({cur_spec_mod})" if cur_spec_mod else cur_prim_norm
                        session_ai_override["engine"] = u_norm
                        session_ai_override["model"] = u_mod_part if AIGenerator.has_api_key(u_norm, ai_api_key) else ""
                        log(f"   🔄 【AI自動切替をセッション維持】{prev_disp} → {raw_used} に切り替わったため、以降のターゲットも {raw_used} を優先使用します")
                except Exception:
                    pass
            db_action_map = {
                "follow": "FOLLOW",
                "like": "LIKE",
                "reply": "REPLY",
                "reply_ai": "REPLY",
                "dm": "DM",
                "quote": "QUOTE",
                "quote_ai": "QUOTE",
            }

            session_screened_users = set()
            session_filter_decisions = {}
            session_skipped_targets = set()
            extracted_session_keys = set()
            session_liked_urls = set()
            session_followed_users = set()

            def append_collected_items(found_items, source_label: str, dest_list: list):
                for item in found_items:
                    if isinstance(item, dict):
                        user = item.get("screen_name") or item.get("username") or ""
                        t_url = item.get("tweet_url", "")
                        d_name = item.get("display_name", "")
                        t_text = item.get("tweet_text", "")
                        p_text = item.get("parent_tweet_text", "")
                        prof_info = item.get("profile_info", "")
                        m_info = item.get("media_info", "")
                        q_text = item.get("quoted_text", "")
                        is_rep = bool(item.get("is_reply", False))
                    else:
                        user = str(item)
                        t_url = ""
                        d_name = ""
                        t_text = ""
                        p_text = ""
                        prof_info = ""
                        m_info = ""
                        q_text = ""
                        is_rep = False
                    if tf_mode == "off":
                        config_mgr.append_discovered_target(user, source_label, target_path_override=acc_target_path, tweet_url=t_url, display_name=d_name)
                    clean_u = normalize_screen_name(user)
                    norm_t_url = normalize_tweet_url(t_url) if t_url else ""
                    eff_t_url = norm_t_url or t_url
                    if norm_t_url:
                        is_dup_in_list = any(normalize_tweet_url(t.get("ツイートURL") or "").lower() == norm_t_url.lower() for t in dest_list)
                    else:
                        is_dup_in_list = any(t.get("アカウント名", "").lower() == clean_u.lower() and not t.get("ツイートURL") for t in dest_list)
                    if clean_u and not is_dup_in_list:
                        dest_list.append({
                            "アカウント名": clean_u,
                            "ターゲットURL": eff_t_url if eff_t_url else f"https://x.com/{clean_u}",
                            "ツイートURL": eff_t_url,
                            "ツイート本文": t_text,
                            "親ツイート本文": p_text,
                            "プロフィール情報": prof_info,
                            "添付情報": m_info,
                            "引用元ポスト": q_text,
                            "取得元": source_label,
                            "is_reply": is_rep,
                            "個別メッセージ": "",
                            "ステータス": "未送信",
                            "表示名": d_name
                        })
                if tf_mode == "off" and found_items:
                    acc_excel_fp = _sync_acc_excel_fingerprint() or acc_excel_fp

            def collect_targets_for_mode(m_type: str, m_label: str, act_key: str = "dm", force_refresh: bool = False, collect_limit_override: int = 0) -> list[dict]:
                db_action_type = db_action_map.get(act_key, act_key.upper())
                if act_key in ("dm",):
                    cmd_kind, cmd_suffix = "dm", "DM"
                elif act_key in ("reply", "reply_ai"):
                    cmd_kind, cmd_suffix = "reply", "リプライ"
                elif act_key in ("quote", "quote_ai"):
                    cmd_kind, cmd_suffix = "quote", "引用RT"
                else:
                    cmd_kind, cmd_suffix = "default", "共通"

                cmd_search_keywords = acc_search_keywords_map.get(cmd_kind, [])
                cmd_reply_urls = acc_reply_urls_map.get(cmd_kind, [])
                cmd_follow_urls = acc_follow_urls_map.get(cmd_kind, [])

                eff_read_limit = collect_limit_override if collect_limit_override > 0 else target_read_limit
                if tf_mode != "off" and m_type != "LIST" and eff_read_limit > 0 and collect_limit_override <= 0:
                    eff_read_limit = max(eff_read_limit * 4, 40)

                cache_key = (m_type, db_action_type, cmd_kind)
                if not force_refresh and cache_key in mode_targets_cache:
                    cached = mode_targets_cache[cache_key]
                    log(f"   ♻️ [{m_label}/{db_action_type}] 収集済みキャッシュから {len(cached)} 件の完全新規ターゲットを再利用します")
                    return cached

                check_pause_state(f"モード [{m_label}] ターゲット収集前")
                try:
                    browser_ctrl.activate_window()
                except Exception:
                    pass
                collected = []

                def should_skip_target(cand_user: str, cand_tweet_url: str = "") -> bool:
                    clean_u = normalize_screen_name(cand_user)
                    if not clean_u or is_placeholder_target(clean_u):
                        return True
                    if clean_u.lower() in session_screened_users:
                        return True
                    if (db_action_type, clean_u.lower()) in session_skipped_targets:
                        return True
                    if db_mgr.is_user_unavailable(clean_u):
                        return True
                    if db_mgr.is_registered_in_db(clean_u, action_type=db_action_type, target_url=cand_tweet_url):
                        return True
                    norm_u = normalize_tweet_url(cand_tweet_url) if cand_tweet_url else ""
                    if norm_u:
                        if any((t.get("ツイートURL") or "").lower() == norm_u.lower() for t in collected):
                            return True
                    if any((t.get("アカウント名") or "").lower() == clean_u.lower() for t in collected):
                        return True
                    return False

                def fast_ng_pre_filter(cand_item: dict) -> bool:
                    if tf_mode == "off" or not tf_ng_words or not isinstance(cand_item, dict):
                        return False
                    hit_w = match_fast_ng_word(
                        cand_item.get("screen_name", ""),
                        cand_item.get("display_name", ""),
                        cand_item.get("tweet_text", ""),
                        cand_item.get("parent_tweet_text", ""),
                        cand_item.get("profile_info", ""),
                    )
                    if not hit_w:
                        return False
                    cu = normalize_screen_name(cand_item.get("screen_name") or "")
                    tu = normalize_tweet_url(cand_item.get("tweet_url") or "") or str(cand_item.get("tweet_url") or "")
                    if cu:
                        session_screened_users.add(cu.lower())
                        session_skipped_targets.add((db_action_type, cu.lower()))
                        if record_db_on_skip:
                            try:
                                db_mgr.record_sent(cu, account_id, db_action_type, "SKIPPED_NG_WORD", f"第1段階NGワード除外:{hit_w[:30]}", target_url=tu)
                            except Exception:
                                pass
                    return True

                ng_pre_filter_arg = fast_ng_pre_filter if (tf_mode != "off" and tf_ng_words) else None

                def remaining_limit() -> int:
                    if eff_read_limit <= 0:
                        return 0
                    return max(0, eff_read_limit - len(collected))

                def _order_candidates_by_history(items: list, history_vals: list[str], key_fn, mode_lbl: str, item_type_lbl: str) -> list:
                    if not items:
                        return items
                    order_map = {}
                    for idx_h, hv in enumerate(history_vals or []):
                        nh = str(hv or "").strip().rstrip("/").lower()
                        if nh:
                            order_map[nh] = idx_h
                    unvisited = []
                    visited = []
                    for it in items:
                        nk = str(key_fn(it) or "").strip().rstrip("/").lower()
                        if nk in order_map:
                            visited.append((order_map[nk], it))
                        else:
                            unvisited.append(it)
                    random.shuffle(unvisited)
                    visited.sort(key=lambda pair: pair[0])
                    ordered = unvisited + [pair[1] for pair in visited]
                    if visited and len(ordered) >= 2:
                        last_used_lbl = key_fn(visited[-1][1])
                        log(f"   ⏭️ [{mode_lbl}] 履歴を引き継ぎ、未巡回・古い{item_type_lbl}を優先（直近使用「{last_used_lbl}」は末尾へ配置）")
                    return ordered

                if m_type in ["SEARCH", "SEARCH_LATEST", "SEARCH_TOP"]:
                    stype_override = "話題" if m_type == "SEARCH_TOP" else "最新"
                    if cmd_search_keywords:
                        kw_candidates = list(cmd_search_keywords)
                        kw_meta_key = f"last_used_search_keyword_{cmd_kind}"
                        kw_hist_key = f"history_search_keyword_{cmd_kind}"
                        kw_hist = db_mgr.get_meta_history_list(kw_hist_key)
                        last_kw = db_mgr.get_meta(kw_meta_key, "") or db_mgr.get_meta("last_used_search_keyword", "")
                        if last_kw and all(str(x).strip().rstrip("/").lower() != str(last_kw).strip().rstrip("/").lower() for x in kw_hist):
                            kw_hist.append(last_kw)
                        kw_candidates = _order_candidates_by_history(
                            kw_candidates,
                            kw_hist,
                            lambda x: x.get("keyword", ""),
                            m_label,
                            "キーワード",
                        )
                        log(f"🔍 [{m_label}/{cmd_suffix}] 完全新規ターゲット収集開始 (登録キーワード: {len(kw_candidates)}件 / 収集上限: {eff_read_limit if eff_read_limit > 0 else '無制限'}件)...")
                        last_yielded_kw = ""
                        first_accessed_kw = ""
                        for kw_idx, kw_item in enumerate(kw_candidates, start=1):
                            rem = remaining_limit()
                            if eff_read_limit > 0 and rem <= 0:
                                break
                            kw = kw_item.get("keyword")
                            if kw:
                                kw_str = str(kw).strip()
                                if not first_accessed_kw:
                                    first_accessed_kw = kw_str
                                db_mgr.set_meta(kw_meta_key, kw_str)
                                db_mgr.record_meta_history_item(kw_hist_key, kw_str, max_len=100)
                            before_kw_cnt = len(collected)
                            if m_type == "SEARCH_TOP":
                                stype = "話題"
                            elif m_type == "SEARCH_LATEST":
                                stype = "最新"
                            else:
                                stype = str(kw_item.get("search_type") or stype_override).strip() or stype_override
                            found = browser_ctrl.collect_targets_from_search(kw, search_type=stype, scroll_limit=scroll_limit, max_targets=rem, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                            append_collected_items(found, f"{m_label}:{kw}", collected)
                            if len(collected) > before_kw_cnt and kw:
                                last_yielded_kw = str(kw).strip()
                            if eff_read_limit > 0:
                                if len(collected) >= eff_read_limit:
                                    log(f"   ✅ [{m_label}] 収集上限 ({len(collected)}/{eff_read_limit}件) に達したため探索を終了します。")
                                    break
                                elif kw_idx < len(kw_candidates):
                                    log(f"   ℹ️ [{m_label}] キーワード「{kw}」終了時点で {len(collected)}/{eff_read_limit}件 のため、別ワードへ移動して目標人数まで取得を続けます...")
                            else:
                                if len(collected) > 0:
                                    break
                                elif kw_idx < len(kw_candidates):
                                    log(f"   ℹ️ [{m_label}] キーワード「{kw}」は新規0件だったため、別ワードへフォールバックします...")
                        save_kw = last_yielded_kw or first_accessed_kw
                        if save_kw:
                            db_mgr.set_meta(kw_meta_key, save_kw)
                            db_mgr.record_meta_history_item(kw_hist_key, save_kw, max_len=100)
                    else:
                        kw_sheet_disp = f"{cmd_suffix}_リスト (検索キーワード列)" if cmd_kind != "default" else "検索キーワード"
                        log(f"   ℹ️ [{m_label}] 「{kw_sheet_disp}」にキーワード未登録のため、「相互フォロー」で探索します。")
                        found = browser_ctrl.collect_targets_from_search("相互フォロー", search_type=stype_override, scroll_limit=scroll_limit, max_targets=eff_read_limit, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                        append_collected_items(found, f"{m_label}:相互フォロー", collected)

                elif m_type == "EXPLORE_TOPICS":
                    log(f"🔥 [話題の検索] X探索「話題を検索」タブからランダムにワードを選び、DB未登録の話題のポスト(Top)を収集開始 (上限: {eff_read_limit}件)...")
                    exp_hist_key = "history_explore_話題を検索"
                    exp_hist = db_mgr.get_meta_history_list(exp_hist_key)
                    last_explore_kw = (exp_hist[-1] if exp_hist else "") or db_mgr.get_meta("last_used_explore_話題を検索", "")
                    used_explore_kws = []
                    found = browser_ctrl.collect_targets_from_explore(
                        tab_type="話題を検索",
                        scroll_limit=scroll_limit,
                        max_targets=eff_read_limit,
                        should_skip_fn=should_skip_target,
                        last_used_topic=last_explore_kw,
                        out_used_topics=used_explore_kws,
                        pre_filter_fn=ng_pre_filter_arg,
                    )
                    append_collected_items(found, "話題の検索", collected)
                    if used_explore_kws:
                        for uk in used_explore_kws:
                            db_mgr.record_meta_history_item(exp_hist_key, uk, max_len=100)
                        db_mgr.set_meta("last_used_explore_話題を検索", used_explore_kws[-1])

                elif m_type == "HOME_FOR_YOU":
                    log(f"🏠 [HOMEおすすめ] タイムラインからDB未登録ターゲット収集開始 (上限: {eff_read_limit}件)...")
                    found = browser_ctrl.collect_targets_from_home(tab_type="おすすめ", scroll_limit=scroll_limit, max_targets=eff_read_limit, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                    append_collected_items(found, "HOMEおすすめ", collected)

                elif m_type == "HOME_FOLLOWING":
                    log(f"🏠 [HOMEフォロー中] タイムラインからDB未登録ターゲット収集開始 (上限: {eff_read_limit}件)...")
                    found = browser_ctrl.collect_targets_from_home(tab_type="フォロー中", scroll_limit=scroll_limit, max_targets=eff_read_limit, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                    append_collected_items(found, "HOMEフォロー中", collected)

                elif m_type == "URL_REPLY":
                    if cmd_reply_urls:
                        rep_meta_key = f"last_used_reply_url_{cmd_kind}"
                        rep_hist_key = f"history_reply_url_{cmd_kind}"
                        rep_hist = db_mgr.get_meta_history_list(rep_hist_key)
                        last_reply_url = db_mgr.get_meta(rep_meta_key, "") or db_mgr.get_meta("last_used_reply_url", "")
                        if last_reply_url and all(str(x).strip().rstrip("/").lower() != str(last_reply_url).strip().rstrip("/").lower() for x in rep_hist):
                            rep_hist.append(last_reply_url)
                        shuffled_reply_urls = _order_candidates_by_history(
                            list(cmd_reply_urls),
                            rep_hist,
                            lambda u: u,
                            "URLリスト（リプライ）",
                            "URL",
                        )
                        single_url_mode = (reply_url_loop_limit == 0)
                        urls_to_visit = list(shuffled_reply_urls)
                        source_urls_sig = hashlib.sha256(
                            "\n".join(sorted({str(u).strip().rstrip("/").lower() for u in (cmd_reply_urls or []) if str(u).strip()})).encode("utf-8")
                        ).hexdigest()
                        hop_state_key = f"url_reply_hop_state_{cmd_kind}"
                        saved_hop = db_mgr.get_meta_json(hop_state_key, {})
                        saved_hop_ts = float(saved_hop.get("updated_at") or 0.0) if isinstance(saved_hop, dict) else 0.0
                        saved_hop_sig = str(saved_hop.get("source_urls_sig") or "") if isinstance(saved_hop, dict) else ""
                        if (
                            isinstance(saved_hop, dict)
                            and saved_hop_sig == source_urls_sig
                            and (saved_hop_ts <= 0.0 or (time.time() - saved_hop_ts) < 7 * 86400.0)
                        ):
                            visited_reply_accounts = {str(x).lower() for x in (saved_hop.get("visited_reply_accounts") or []) if str(x).strip()}
                            visited_parent_urls = {str(x).lower() for x in (saved_hop.get("visited_parent_urls") or []) if str(x).strip()}
                            pending_parent_urls = [str(x) for x in (saved_hop.get("pending_parent_urls") or []) if str(x).strip()][:120]
                            pending_hop_accounts = [str(x) for x in (saved_hop.get("pending_hop_accounts") or []) if str(x).strip()][:120]
                        else:
                            visited_reply_accounts = set()
                            visited_parent_urls = set()
                            pending_parent_urls = []
                            pending_hop_accounts = []
                        if clean_account_id:
                            visited_reply_accounts.add(clean_account_id.lower())

                        def _save_reply_hop_state():
                            try:
                                db_mgr.set_meta_json(hop_state_key, {
                                    "updated_at": time.time(),
                                    "source_urls_sig": source_urls_sig,
                                    "pending_parent_urls": pending_parent_urls[:120],
                                    "pending_hop_accounts": pending_hop_accounts[:120],
                                    "visited_parent_urls": list(visited_parent_urls)[-200:],
                                    "visited_reply_accounts": list(visited_reply_accounts)[-200:],
                                })
                            except Exception:
                                pass

                        log(f"💬 [URLリスト（リプライ）/{cmd_suffix}] DB未登録ターゲット収集開始 (登録URL: {len(cmd_reply_urls)}件 / {'目標人数到達まで巡回' if single_url_mode else f'巡回上限: {reply_url_loop_limit}件'} / 収集上限: {eff_read_limit if eff_read_limit > 0 else '無制限'}件 / 親ホップ上限: {reply_parent_hop_limit}回)...")
                        last_yielded_reply_url = ""
                        first_accessed_reply_url = ""

                        for r_idx, rurl in enumerate(urls_to_visit, start=1):
                            if not single_url_mode and r_idx > reply_url_loop_limit and len(collected) > 0:
                                break
                            rem = remaining_limit()
                            if eff_read_limit > 0 and rem <= 0:
                                break
                            if rurl:
                                rurl_str = str(rurl).strip()
                                if not first_accessed_reply_url:
                                    first_accessed_reply_url = rurl_str
                                db_mgr.set_meta(rep_meta_key, rurl_str)
                                db_mgr.record_meta_history_item(rep_hist_key, rurl_str, max_len=100)
                            before_rurl_cnt = len(collected)
                            owner_cand = normalize_screen_name(rurl).lower()
                            if "/status/" not in rurl and owner_cand:
                                visited_reply_accounts.add(owner_cand)
                            discovered_parents = []
                            log(f"   📍 登録URL [{r_idx}/{len(urls_to_visit)}]: {rurl}")
                            allow_deleted_parent_profile_target = db_action_type in ("DM", "FOLLOW")
                            found = browser_ctrl.collect_targets_from_replies(
                                rurl,
                                scroll_limit=scroll_limit,
                                max_targets=rem,
                                should_skip_fn=should_skip_target,
                                exclude_owner=True,
                                out_parent_candidates=discovered_parents,
                                include_reply_to_mentions=allow_deleted_parent_profile_target,
                                pre_filter_fn=ng_pre_filter_arg,
                            )
                            append_collected_items(found, f"URLリスト（リプライ）:{rurl}", collected)
                            if len(collected) > before_rurl_cnt and rurl:
                                last_yielded_reply_url = str(rurl).strip()
                            for pu in discovered_parents:
                                p_norm = (normalize_tweet_url(pu) or pu).lower()
                                if p_norm and p_norm not in visited_parent_urls and pu not in pending_parent_urls:
                                    pending_parent_urls.append(pu)
                            _save_reply_hop_state()
                            if eff_read_limit > 0 and len(collected) >= eff_read_limit:
                                log(f"   ✅ [URLリスト（リプライ）] 収集上限 ({len(collected)}/{eff_read_limit}件) に達したため登録URL探索を完了します。")
                                break
                            if single_url_mode:
                                if eff_read_limit <= 0 and len(collected) > 0:
                                    break
                                if r_idx < len(urls_to_visit):
                                    log(f"   ℹ️ [URLリスト（リプライ）] 現時点 {len(collected)}/{eff_read_limit}件 のため、別URLへ移動して取得を続けます...")
                            else:
                                if r_idx >= reply_url_loop_limit and len(collected) > 0:
                                    break
                                if len(collected) == 0 and r_idx < len(urls_to_visit):
                                    log(f"   ℹ️ [URLリスト（リプライ）] 新規0件だったため、別URLへフォールバックします...")

                        save_reply_url = last_yielded_reply_url or first_accessed_reply_url
                        if save_reply_url:
                            db_mgr.set_meta(rep_meta_key, save_reply_url)
                            db_mgr.record_meta_history_item(rep_hist_key, save_reply_url, max_len=100)

                        need_more = (eff_read_limit > 0 and len(collected) < eff_read_limit) or (eff_read_limit <= 0 and len(collected) == 0)
                        if need_more and reply_parent_hop_limit > 0 and pending_parent_urls:
                            log(f"   🔄 [URLリスト（リプライ）] 登録URLで目標未達 ({len(collected)}/{eff_read_limit}件) のため、親ポスト経由ホップ探索（最大{reply_parent_hop_limit}ホップ / 一時巡回）を開始します...")
                            hop_count = 0
                            while hop_count < reply_parent_hop_limit:
                                if eff_read_limit > 0 and len(collected) >= eff_read_limit:
                                    break
                                check_pause_state(f"親ポスト連鎖ホップ ({hop_count + 1}/{reply_parent_hop_limit}) 前")

                                while not pending_hop_accounts and pending_parent_urls:
                                    p_url = pending_parent_urls.pop(0)
                                    p_norm = (normalize_tweet_url(p_url) or p_url).lower()
                                    if p_norm in visited_parent_urls:
                                        continue
                                    visited_parent_urls.add(p_norm)
                                    repliers = browser_ctrl.collect_repliers_from_parent_post(
                                        p_url,
                                        exclude_users=visited_reply_accounts,
                                        max_candidates=12,
                                    )
                                    for ru in repliers:
                                        ru_low = normalize_screen_name(ru).lower()
                                        if not ru_low or ru_low in visited_reply_accounts or db_mgr.is_user_unavailable(ru_low):
                                            continue
                                        if all(ru_low != normalize_screen_name(x).lower() for x in pending_hop_accounts):
                                            pending_hop_accounts.append(ru)

                                if not pending_hop_accounts:
                                    _save_reply_hop_state()
                                    log(f"   ℹ️ [親ポスト連鎖ホップ] これ以上辿れる未訪問の親ポスト・別リプライ主が無いため終了します ({hop_count}/{reply_parent_hop_limit}ホップ)。")
                                    break

                                next_u = pending_hop_accounts.pop(0)
                                nu_low = normalize_screen_name(next_u).lower()
                                if not nu_low or nu_low in visited_reply_accounts or db_mgr.is_user_unavailable(nu_low):
                                    _save_reply_hop_state()
                                    continue
                                visited_reply_accounts.add(nu_low)
                                hop_count += 1
                                rem = remaining_limit()
                                hop_url = f"https://x.com/{next_u}/with_replies"
                                log(f"   🔁 [親ポスト連鎖ホップ {hop_count}/{reply_parent_hop_limit}] @{next_u}/with_replies から親ポスト側ターゲットを探索中...")
                                hop_parents = []
                                allow_deleted_parent_profile_target = db_action_type in ("DM", "FOLLOW")
                                hop_found = browser_ctrl.collect_targets_from_replies(
                                    hop_url,
                                    scroll_limit=scroll_limit,
                                    max_targets=rem,
                                    should_skip_fn=should_skip_target,
                                    exclude_owner=True,
                                    out_parent_candidates=hop_parents,
                                    include_reply_to_mentions=allow_deleted_parent_profile_target,
                                    pre_filter_fn=ng_pre_filter_arg,
                                )
                                append_collected_items(hop_found, f"親ホップ{hop_count}:@{next_u}", collected)
                                for hpu in hop_parents:
                                    hp_norm = (normalize_tweet_url(hpu) or hpu).lower()
                                    if hp_norm and hp_norm not in visited_parent_urls and hpu not in pending_parent_urls:
                                        pending_parent_urls.append(hpu)
                                _save_reply_hop_state()

                                if eff_read_limit > 0 and len(collected) >= eff_read_limit:
                                    log(f"   🎯 [親ポスト連鎖ホップ] 新規ターゲット上限 ({eff_read_limit}件) に達したため、ホップ探索を完了します ({hop_count}/{reply_parent_hop_limit}ホップ)。")
                                    break
                                if eff_read_limit <= 0 and len(collected) > 0:
                                    break
                    else:
                        rep_sheet_disp = f"{cmd_suffix}_リスト (リプURL列)" if cmd_kind != "default" else "URLリスト_リプライ"
                        log(f"   ℹ️ [URLリスト（リプライ）] 「{rep_sheet_disp}」に対象URLが未登録のためスキップします。")

                elif m_type == "URL_FOLLOW":
                    if cmd_follow_urls:
                        fol_meta_key = f"last_used_follow_url_{cmd_kind}"
                        fol_hist_key = f"history_follow_url_{cmd_kind}"
                        fol_hist = db_mgr.get_meta_history_list(fol_hist_key)
                        last_follow_url = db_mgr.get_meta(fol_meta_key, "") or db_mgr.get_meta("last_used_follow_url", "")
                        if last_follow_url and all(str(x).strip().rstrip("/").lower() != str(last_follow_url).strip().rstrip("/").lower() for x in fol_hist):
                            fol_hist.append(last_follow_url)
                        follow_candidates = _order_candidates_by_history(
                            list(cmd_follow_urls),
                            fol_hist,
                            lambda u: u,
                            "URLリスト（フォロー）",
                            "URL",
                        )
                        log(f"👥 [URLリスト（フォロー）/{cmd_suffix}] DB未登録ターゲット収集開始 (登録URL: {len(follow_candidates)}件 / 収集上限: {eff_read_limit if eff_read_limit > 0 else '無制限'}件)...")
                        last_yielded_follow_url = ""
                        first_accessed_follow_url = ""
                        for f_idx, furl in enumerate(follow_candidates, start=1):
                            rem = remaining_limit()
                            if eff_read_limit > 0 and rem <= 0:
                                break
                            if furl:
                                furl_str = str(furl).strip()
                                if not first_accessed_follow_url:
                                    first_accessed_follow_url = furl_str
                                db_mgr.set_meta(fol_meta_key, furl_str)
                                db_mgr.record_meta_history_item(fol_hist_key, furl_str, max_len=100)
                            before_furl_cnt = len(collected)
                            found = browser_ctrl.collect_targets_from_follow(furl, scroll_limit=scroll_limit, max_targets=rem, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                            append_collected_items(found, f"URLリスト（フォロー）:{furl}", collected)
                            if len(collected) > before_furl_cnt and furl:
                                last_yielded_follow_url = str(furl).strip()
                            if eff_read_limit > 0:
                                if len(collected) >= eff_read_limit:
                                    log(f"   ✅ [URLリスト（フォロー）] 収集上限 ({len(collected)}/{eff_read_limit}件) に達したため探索を終了します。")
                                    break
                                elif f_idx < len(follow_candidates):
                                    log(f"   ℹ️ [URLリスト（フォロー）] {furl} 終了時点で {len(collected)}/{eff_read_limit}件 のため、別URLへ移動して目標人数まで取得を続けます...")
                            else:
                                if len(collected) > 0:
                                    break
                                elif f_idx < len(follow_candidates):
                                    log(f"   ℹ️ [URLリスト（フォロー）] {furl} は新規0件だったため、別URLへフォールバックします...")
                        save_follow_url = last_yielded_follow_url or first_accessed_follow_url
                        if save_follow_url:
                            db_mgr.set_meta(fol_meta_key, save_follow_url)
                            db_mgr.record_meta_history_item(fol_hist_key, save_follow_url, max_len=100)
                    else:
                        fol_sheet_disp = f"{cmd_suffix}_リスト (フォローURL列)" if cmd_kind != "default" else "URLリスト_フォロー"
                        log(f"   ℹ️ [URLリスト（フォロー）] 「{fol_sheet_disp}」に対象URLが未登録のためスキップします。")

                elif m_type == "NEWS":
                    log(f"📰 [ニュース] 探索タブからランダムにワードを選び、DB未登録の話題のポスト(Top)を収集開始 (上限: {eff_read_limit}件)...")
                    news_hist_key = "history_explore_ニュース"
                    news_hist = db_mgr.get_meta_history_list(news_hist_key)
                    last_news_kw = (news_hist[-1] if news_hist else "") or db_mgr.get_meta("last_used_explore_ニュース", "")
                    used_news_kws = []
                    found = browser_ctrl.collect_targets_from_explore(
                        tab_type="ニュース",
                        scroll_limit=scroll_limit,
                        max_targets=eff_read_limit,
                        should_skip_fn=should_skip_target,
                        last_used_topic=last_news_kw,
                        out_used_topics=used_news_kws,
                        pre_filter_fn=ng_pre_filter_arg,
                    )
                    append_collected_items(found, "ニュース", collected)
                    if used_news_kws:
                        for nk in used_news_kws:
                            db_mgr.record_meta_history_item(news_hist_key, nk, max_len=100)
                        db_mgr.set_meta("last_used_explore_ニュース", used_news_kws[-1])

                elif m_type == "TRENDS":
                    log(f"📈 [トレンド] 探索タブからランダムにワードを選び、DB未登録の話題のポスト(Top)を収集開始 (上限: {eff_read_limit}件)...")
                    trend_hist_key = "history_explore_トレンド"
                    trend_hist = db_mgr.get_meta_history_list(trend_hist_key)
                    last_trend_kw = (trend_hist[-1] if trend_hist else "") or db_mgr.get_meta("last_used_explore_トレンド", "")
                    used_trend_kws = []
                    found = browser_ctrl.collect_targets_from_explore(
                        tab_type="トレンド",
                        scroll_limit=scroll_limit,
                        max_targets=eff_read_limit,
                        should_skip_fn=should_skip_target,
                        last_used_topic=last_trend_kw,
                        out_used_topics=used_trend_kws,
                        pre_filter_fn=ng_pre_filter_arg,
                    )
                    append_collected_items(found, "トレンド", collected)
                    if used_trend_kws:
                        for tk_val in used_trend_kws:
                            db_mgr.record_meta_history_item(trend_hist_key, tk_val, max_len=100)
                        db_mgr.set_meta("last_used_explore_トレンド", used_trend_kws[-1])

                elif m_type == "LIST":
                    log(f"📑 [リスト送信] Excel「{os.path.basename(acc_target_path)}」からDB未登録ターゲットを読込中...")
                    raw_list = config_mgr.load_targets(limit=0, target_path_override=acc_target_path)
                    for item in raw_list:
                        cu = normalize_screen_name(item.get("アカウント名") or item.get("ターゲットURL") or "")
                        tu = normalize_tweet_url(item.get("ツイートURL") or item.get("ターゲットURL") or "")
                        if should_skip_target(cu, tu):
                            continue
                        collected.append(item)
                        if eff_read_limit > 0 and len(collected) >= eff_read_limit:
                            break

                elif m_type == "MUTUAL":
                    log(f"🤝 [相互フォロー検索] DB未登録ターゲット収集開始 (上限: {eff_read_limit}件)...")
                    found = browser_ctrl.collect_targets_from_search("相互フォロー", search_type="最新", scroll_limit=scroll_limit, max_targets=eff_read_limit, should_skip_fn=should_skip_target, pre_filter_fn=ng_pre_filter_arg)
                    append_collected_items(found, "相互フォロー検索", collected)

                trigger_rate_limit_abort_if_needed("", "", f"ターゲット収集:{m_label}")
                mode_targets_cache[cache_key] = collected
                return collected

            def pick_next_template(kind: str, candidates: list[str], fallback_default: str) -> str:
                unique_cands = []
                for c in (candidates or []):
                    cs = str(c or "").strip()
                    if cs and cs not in unique_cands:
                        unique_cands.append(cs)
                if not unique_cands:
                    return fallback_default
                meta_key = f"last_used_template_{kind}"
                last_used = (db_mgr.get_meta(meta_key, "") or "").strip()
                if last_used and last_used in unique_cands:
                    next_idx = (unique_cands.index(last_used) + 1) % len(unique_cands)
                    chosen = unique_cands[next_idx]
                else:
                    chosen = unique_cands[0]
                db_mgr.set_meta(meta_key, chosen)
                return chosen

            def generate_ai_or_template_text(
                kind: str,
                target_screen_name: str,
                resolved_disp: str,
                tweet_url: str,
                use_ai: bool,
                cached_tweet_text: str = "",
                cached_parent_text: str = "",
                is_reply_target: bool = False,
                cached_media_info: str = "",
                cached_profile_info: str = "",
                cached_recent_posts: list[str] | None = None,
                cached_quoted_text: str = "",
                meta_out: dict | None = None,
            ) -> str:
                db_act_kind = kind.upper()
                recent_sent_list: list[str] = []
                seen_recent_set: set[str] = set()
                try:
                    for txt_db in (db_mgr.get_recent_sent_messages(clean_account_id, db_act_kind, limit=15) or []):
                        s_db = str(txt_db or "").strip()
                        if s_db and s_db not in seen_recent_set:
                            seen_recent_set.add(s_db)
                            recent_sent_list.append(s_db)
                except Exception:
                    pass
                try:
                    for txt_xl in (config_mgr.load_recent_sent_texts_from_excel(target_path_override=acc_target_path, action_type=kind, limit=15) or []):
                        s_xl = str(txt_xl or "").strip()
                        if s_xl and s_xl not in seen_recent_set:
                            seen_recent_set.add(s_xl)
                            recent_sent_list.append(s_xl)
                except Exception:
                    pass
                recent_sent_list = recent_sent_list[:18]
                if isinstance(meta_out, dict):
                    meta_out["gen_mode"] = "AI" if use_ai else "固定"
                    meta_out["ai_label"] = ""

                if use_ai and ai_engine and str(ai_engine).strip().lower() not in ["none", "off", "無効"]:
                    try:
                        from ai_generator import AIGenerator, AIDedicatedWindowManager
                        post_txt = (cached_tweet_text or "").strip()
                        parent_txt = (cached_parent_text or "").strip()
                        media_txt = (cached_media_info or "").strip()
                        profile_txt = (cached_profile_info or "").strip()
                        recent_posts_list = [str(x).strip() for x in (cached_recent_posts or []) if str(x or "").strip()]
                        quoted_txt = (cached_quoted_text or "").strip()

                        eff_prompt_cfg = acc_dm_prompt_cfg if kind == "dm" else (acc_reply_prompt_cfg if kind == "reply" else acc_quote_prompt_cfg)
                        fp_raw_cfg = str(eff_prompt_cfg.get("free_prompt", "") or "").strip()
                        pf_raw_cfg = str(eff_prompt_cfg.get("post_format", "__AUTO__") or "__AUTO__").strip()
                        _off_tokens = {"off", "none", "false", "0", "なし", "無効", "不要", "使わない"}
                        fp_active_txt = "" if fp_raw_cfg.lower() in _off_tokens else fp_raw_cfg
                        pf_active_txt = "" if pf_raw_cfg.lower() in _off_tokens else pf_raw_cfg
                        combined_prompt_cfg_txt = f"{fp_active_txt}\n{pf_active_txt}".strip()

                        has_target_post_info_sec = (
                            bool(pf_active_txt)
                            or ("対象の投稿情報" in fp_active_txt)
                            or ("対象投稿情報" in fp_active_txt)
                            or ("{投稿情報}" in fp_active_txt)
                        )
                        wants_media = any(k in combined_prompt_cfg_txt for k in ("{添付情報}", "{画像情報}", "添付", "画像"))
                        wants_profile = has_target_post_info_sec or any(
                            k in combined_prompt_cfg_txt.lower()
                            for k in ("{プロフィール情報}", "{プロフィール文章}", "プロフィール", "プロフ", "自己紹介", "bio")
                        )
                        wants_recent_posts = has_target_post_info_sec or any(
                            k in combined_prompt_cfg_txt
                            for k in (
                                "{直近ポスト}", "{過去ポスト}", "{直近ツイート}", "{過去ツイート}", "{過去の投稿}",
                                "直近ポスト", "過去ポスト", "過去の投稿", "過去投稿", "過去のポスト", "直近投稿", "過去ツイート", "直近ツイート",
                            )
                        )
                        wants_parent = any(k in combined_prompt_cfg_txt for k in ("{元ポスト}", "元ポスト", "元ツイート", "親ポスト"))
                        wants_quoted = any(k in combined_prompt_cfg_txt for k in ("{引用元ポスト}", "{引用ポスト}", "引用元"))

                        need_ctx_fetch = False
                        if tweet_url and "/status/" in tweet_url:
                            if not post_txt:
                                need_ctx_fetch = True
                            elif (is_reply_target or post_txt.lstrip().startswith("@") or wants_parent) and not parent_txt:
                                need_ctx_fetch = True
                            elif wants_media and not media_txt:
                                need_ctx_fetch = True
                            elif wants_quoted and not quoted_txt:
                                need_ctx_fetch = True

                        if need_ctx_fetch:
                            try:
                                ctx = browser_ctrl.get_tweet_context_from_url(tweet_url)
                                if isinstance(ctx, dict):
                                    if not post_txt and ctx.get("tweet_text"):
                                        post_txt = ctx["tweet_text"].strip()
                                    if not parent_txt and ctx.get("parent_tweet_text"):
                                        parent_txt = ctx["parent_tweet_text"].strip()
                                    if not media_txt and ctx.get("media_info"):
                                        media_txt = str(ctx["media_info"]).strip()
                                    if not quoted_txt and ctx.get("quoted_text"):
                                        quoted_txt = str(ctx["quoted_text"]).strip()
                            except Exception:
                                if not post_txt:
                                    try:
                                        post_txt = browser_ctrl.get_tweet_text_from_url(tweet_url)
                                    except Exception:
                                        post_txt = ""

                        # プロフィール閲覧時は表示名・プロフィール文章・過去の投稿(最大10件)を取得してからAIへ渡す
                        should_visit_profile = (
                            has_target_post_info_sec
                            or (kind == "dm" and (not recent_posts_list or not profile_txt))
                            or (not post_txt)
                            or wants_profile
                            or wants_recent_posts
                        )
                        if target_screen_name and (should_visit_profile or not profile_txt or len(recent_posts_list) < 10):
                            try:
                                snap = browser_ctrl.get_profile_snapshot(
                                    target_screen_name,
                                    allow_navigate=bool(should_visit_profile),
                                    max_recent_posts=10,
                                    scroll_view=True,
                                )
                                if isinstance(snap, dict):
                                    snap_unavail = str(snap.get("unavailable_reason") or "").strip()
                                    if snap_unavail:
                                        log(f"   🚫 [プロフ閲覧スキップ] @{target_screen_name} は {snap_unavail} のためブラックリスト登録してスキップ")
                                        db_mgr.record_sent(target_screen_name, account_id, db_act_kind, "SUSPENDED", snap_unavail, target_url=tweet_url)
                                        return f"__AI_UNAVAILABLE__:{snap_unavail}"
                                    if (not target_display_name or target_display_name.lstrip("@").lower() == target_screen_name.lstrip("@").lower()) and snap.get("display_name"):
                                        target_display_name = str(snap["display_name"]).strip()
                                    if not profile_txt and snap.get("profile_info"):
                                        profile_txt = str(snap["profile_info"]).strip()
                                    snap_recents = [str(x).strip() for x in (snap.get("recent_posts") or []) if str(x or "").strip()]
                                    if len(snap_recents) > len(recent_posts_list):
                                        recent_posts_list = snap_recents
                                    if not post_txt and snap.get("latest_tweet_text"):
                                        post_txt = str(snap["latest_tweet_text"]).strip()
                                    if not tweet_url and snap.get("latest_tweet_url"):
                                        tweet_url = str(snap["latest_tweet_url"]).strip()
                                    if not media_txt and snap.get("latest_media_info"):
                                        media_txt = str(snap["latest_media_info"]).strip()
                                    if not quoted_txt and snap.get("latest_quoted_text"):
                                        quoted_txt = str(snap["latest_quoted_text"]).strip()
                            except Exception:
                                pass

                        if not profile_txt and target_screen_name and wants_profile:
                            try:
                                profile_txt = str(browser_ctrl.get_profile_info(target_screen_name, allow_navigate=True) or "").strip()
                            except Exception:
                                profile_txt = ""

                        if parent_txt:
                            log(f"   🧵 [会話コンテキスト取得] 元ポスト: 「{parent_txt[:35]}...」 / 対象返信: 「{post_txt[:35]}...」")
                        if profile_txt or recent_posts_list or quoted_txt:
                            log(
                                f"   🔎 [対象情報取得] プロフ:{'あり' if profile_txt else 'なし'} | 直近ポスト:{len(recent_posts_list)}件"
                                + (f" | 引用元:あり" if quoted_txt else "")
                                + (f" | 添付:あり" if media_txt else "")
                            )

                        eff_instr = str(eff_prompt_cfg.get("instruction") or "").strip()
                        base_custom_p = eff_instr if eff_prompt_cfg.get("has_sheet") else (eff_instr or ai_prompt_extra)
                        eff_ft_cfg = acc_fixed_text_cfg_map.get(kind) or {}
                        ft_mode = str(eff_ft_cfg.get("fixed_text_mode") or eff_prompt_cfg.get("fixed_text_mode") or "off").strip().lower()
                        ft_list = [str(x).strip() for x in (eff_ft_cfg.get("fixed_texts") or eff_prompt_cfg.get("fixed_texts") or []) if str(x or "").strip()]

                        def _strip_fixed_footers(full_txt: str) -> str:
                            cleaned = str(full_txt or "").strip()
                            if ft_mode in ("sequential", "random") and ft_list:
                                for ft_item in ft_list:
                                    ft_resolved = format_template_message(ft_item, resolved_disp or target_screen_name, target_screen_name, preserve_unresolved=False).strip()
                                    for ft_cand in (ft_resolved, ft_item):
                                        if ft_cand and ft_cand in cleaned:
                                            cleaned = cleaned.replace(ft_cand, "").strip()
                            return cleaned

                        compare_recents = [x for x in (_strip_fixed_footers(r) for r in recent_sent_list) if x] if recent_sent_list else []

                        use_win_flow = AIGenerator.should_launch_ai_window(session_ai_override["engine"], ai_api_key, ai_dedicated_window)

                        def _run_ai_once(extra_anti_dup_note: str = ""):
                            eff_custom_p = f"{base_custom_p}{extra_anti_dup_note}" if extra_anti_dup_note else base_custom_p
                            res = AIGenerator.generate_comment_with_fallback(
                                engine=session_ai_override["engine"],
                                post_url=tweet_url,
                                post_text=post_txt,
                                action_type=kind,
                                target_name=resolved_disp or target_screen_name,
                                api_key=ai_api_key,
                                custom_prompt=eff_custom_p,
                                playwright=browser_ctrl.playwright,
                                page=browser_ctrl.page,
                                use_dedicated_window=ai_dedicated_window,
                                base_dir=base_dir,
                                slot_id=active_slot,
                                headless=eff_headless_mode,
                                parent_post_text=parent_txt,
                                prompt_config=eff_prompt_cfg,
                                model_name=session_ai_override["model"],
                                fallback_spec=ai_fallback_models,
                                logger=log,
                                media_info=media_txt,
                                profile_info=profile_txt,
                                recent_posts=recent_posts_list,
                                quoted_text=quoted_txt,
                                author_id=target_screen_name,
                                my_account_id=clean_account_id,
                                max_same_ai_attempts=eff_same_ai_attempts,
                                output_ng_words=eff_ai_output_ng_words,
                                recent_sent_messages=recent_sent_list,
                            )
                            if use_win_flow and not eff_headless_mode:
                                try:
                                    browser_ctrl.activate_window(force=True)
                                    time.sleep(0.55)
                                except Exception:
                                    pass
                            return res

                        ok_ai, ai_res, used_ai_label = _run_ai_once()

                        def _validate_ai_candidate(raw_out: str) -> tuple[str, str, str]:
                            """Returns ('OK'|'SKIP'|'FALLBACK', value, reason)"""
                            cand = str(raw_out or "").strip()
                            if not cand:
                                return "FALLBACK", "", "空出力"
                            if AIGenerator.is_skip_token_prefix(cand) or AIGenerator.detect_skip_response(cand)[0]:
                                return "SKIP", f"{AIGenerator.SKIP_SIGNAL_PREFIX}{AIGenerator.extract_skip_reason(cand)}", "SKIP指示"
                            if AIGenerator.detect_ai_refusal_response(cand)[0]:
                                ref_rsn = AIGenerator.detect_ai_refusal_response(cand)[1]
                                log(f"   ⏭️ [AI作成拒否・送信防止スキップ] AIがポリシー/倫理上の拒否応答を返したため、そのまま送信せず安全スキップします")
                                return "SKIP", f"{AIGenerator.SKIP_SIGNAL_PREFIX}{ref_rsn}", "拒否応答"
                            if eff_ai_output_ng_words and AIGenerator.detect_ai_output_ng_word(cand, ng_words=eff_ai_output_ng_words)[0]:
                                _, hit_ng_out = AIGenerator.detect_ai_output_ng_word(cand, ng_words=eff_ai_output_ng_words)
                                log(f"   ⏭️ [AI出力NG語句スキップ] AI出力にExcel「NG語句」登録ワード「{hit_ng_out}」が含まれていたため、送信せず安全スキップします")
                                return "SKIP", f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力NG語句「{hit_ng_out}」検知", "NG語句"
                            if AIGenerator.is_prompt_echo(cand, ""):
                                if tf_mode != "off" and tf_strict_no_fallback:
                                    log(f"   ⏭️ [AI出力異常検知・誤爆防止] プロンプト本文の誤取得を検知したため、定型テンプレートへは切替えず安全スキップします")
                                    return "SKIP", f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力異常のため誤爆防止スキップ", "誤爆防止"
                                log(f"   ⚠️ [AI出力異常検知] プロンプト本文の誤取得をブロックしました → 定型テンプレートへフォールバックします")
                                return "FALLBACK", "", "プロンプトエコー"
                            if AIGenerator.is_loading_placeholder(cand):
                                if tf_mode != "off" and tf_strict_no_fallback:
                                    log(f"   ⏭️ [AI出力未完了・誤爆防止] 生成中プレースホルダのままだったため、定型テンプレートへは切替えず安全スキップします")
                                    return "SKIP", f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI生成未完了のため誤爆防止スキップ", "誤爆防止"
                                log(f"   ⚠️ [AI出力未完了検知] 生成中プレースホルダ（「{cand[:20]}」）のままだったため投稿を保留しフォールバックします")
                                return "FALLBACK", "", "未完了プレースホルダ"
                            return "OK", cand, ""

                        if ok_ai and ai_res and ai_res.strip():
                            v_status, v_val, _ = _validate_ai_candidate(ai_res)
                            if v_status == "SKIP":
                                _promote_session_ai_if_switched(used_ai_label, "skip")
                                return v_val
                            elif v_status == "OK":
                                _promote_session_ai_if_switched(used_ai_label, "ok")
                                out_cand = v_val
                                # 直近送信文面との重複チェック＆再生成・自動変化 (#5)
                                if sg_duplicate_guard and compare_recents:
                                    best_cand = out_cand
                                    best_sim, _ = _find_max_similarity(out_cand, compare_recents)
                                    if best_sim >= 0.78:
                                        log(f"   🔀 [文面重複チェック] 直近送信文面との類似度 {best_sim:.2f} >= 0.78 のため表現を変えて再生成を試みます...")
                                        for dup_try in range(1, 3):
                                            anti_dup_hint = (
                                                f"\n\n【表現重複回避指示 #{dup_try}】"
                                                f"直近で送信した文面と表現が重複しています（「{best_cand[:24]}…」のような言い回し・語尾を避けてください）。"
                                                f"同じ主旨を保ちつつ、書き出し・語彙・文構成を大きく変えた自然な文章を作成してください。"
                                            )
                                            ok_r, r_res, r_lbl = _run_ai_once(extra_anti_dup_note=anti_dup_hint)
                                            if ok_r and r_res and r_res.strip():
                                                rv_stat, rv_val, _ = _validate_ai_candidate(r_res)
                                                if rv_stat == "OK":
                                                    r_sim, _ = _find_max_similarity(rv_val, compare_recents)
                                                    if r_sim < best_sim:
                                                        best_cand = rv_val
                                                        best_sim = r_sim
                                                        used_ai_label = r_lbl
                                                    if best_sim < 0.78:
                                                        log(f"   ✅ [文面重複回避成功/{dup_try}回目] 類似度 {best_sim:.2f} に低下しました")
                                                        break
                                                elif rv_stat == "SKIP":
                                                    break
                                        if best_sim >= 0.78:
                                            varied = apply_natural_text_variation(best_cand, compare_recents)
                                            if varied and varied != best_cand:
                                                if not (eff_ai_output_ng_words and AIGenerator.detect_ai_output_ng_word(varied, ng_words=eff_ai_output_ng_words)[0]):
                                                    new_sim, _ = _find_max_similarity(varied, compare_recents)
                                                    log(f"   🔀 [文面自動バリエーション] 類似度 {best_sim:.2f} → {new_sim:.2f} に表現を調整しました")
                                                    best_cand = varied
                                    out_cand = best_cand

                                prim_spec_eng, prim_spec_mod, prim_spec_ov = AIGenerator.parse_engine_list(ai_engine, ai_model)[0]
                                prim_norm, _ = AIGenerator.resolve_engine_and_url(prim_spec_eng, prim_spec_ov or ai_api_key)
                                prim_lbl = f"{prim_norm} ({prim_spec_mod})" if prim_spec_mod else prim_norm
                                if used_ai_label != prim_lbl:
                                    prefix_icon = "🔄 [AI自動切替生成成功"
                                else:
                                    prefix_icon = "🪟 [AI専用ウィンドウ生成成功" if use_win_flow else "🤖 [AI生成成功"
                                log(f"   {prefix_icon}/{used_ai_label}] 「{out_cand[:45]}...」")
                                log(f"   ✅ [AI本文出力確認完了/{used_ai_label}] 本文({len(out_cand)}文字)の出力を確認しました → {'DM送信処理' if kind == 'dm' else 'X投稿処理'}へ進みます")
                                if ft_mode in ("sequential", "random") and ft_list:
                                    if ft_mode == "sequential":
                                        chosen_ft = pick_next_template(f"ai_fixed_{kind}", ft_list, ft_list[0])
                                        ft_mode_lbl = "順番"
                                    else:
                                        chosen_ft = random.choice(ft_list)
                                        ft_mode_lbl = "ランダム"
                                    chosen_ft = format_template_message(chosen_ft, resolved_disp, target_screen_name, preserve_unresolved=True).strip()
                                    if chosen_ft:
                                        out_cand = f"{out_cand.rstrip()}\n\n{chosen_ft}"
                                        log(f"   📌 [AI固定文章挿入/{ft_mode_lbl}] AI出力末尾に改行2つ空けて固定文章({len(chosen_ft)}文字)を結合しました")
                                if isinstance(meta_out, dict):
                                    meta_out["gen_mode"] = "AI"
                                    meta_out["ai_label"] = str(used_ai_label or "").strip()
                                return out_cand
                        else:
                            if tf_mode != "off" and tf_strict_no_fallback:
                                log(f"   ⏭️ [誤爆防止安全スキップ] AI生成に失敗したため、定型テンプレートには切替えず安全スキップします (理由: {ai_res})")
                                return f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI生成失敗のため誤爆防止スキップ"
                            log(f"   ⚠️ AI生成フォールバック (全候補失敗 / 最終理由: {ai_res}) → 定型テンプレートを使用します")
                    except Exception as ai_e:
                        if tf_mode != "off" and tf_strict_no_fallback:
                            log(f"   ⏭️ [誤爆防止安全スキップ] AI生成例外 ({ai_e}) のため、定型テンプレートには切替えず安全スキップします")
                            return f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI生成エラーのため誤爆防止スキップ"
                        log(f"   ⚠️ AI生成通知 ({ai_e}) → 定型テンプレートを使用します")

                if isinstance(meta_out, dict):
                    meta_out["gen_mode"] = "固定"
                    meta_out["ai_label"] = ""
                eff_ft_cfg = acc_fixed_text_cfg_map.get(kind) or {}
                eff_ft_texts = [str(x).strip() for x in (eff_ft_cfg.get("fixed_texts") or []) if str(x or "").strip()]
                eff_ft_mode = str(eff_ft_cfg.get("fixed_text_mode") or "off").strip().lower()
                if kind == "dm":
                    cands = eff_ft_texts or acc_dm_templates or dm_templates
                    default_tpl = "{name}さん、はじめまして！ご連絡ありがとうございます。今後ともよろしくお願いいたします。"
                elif kind == "reply":
                    cands = eff_ft_texts or acc_reply_templates or reply_templates
                    default_tpl = "大変参考になります！有益な情報をありがとうございます✨"
                else:
                    cands = eff_ft_texts or acc_quote_templates or quote_templates
                    default_tpl = "大変有益なポストです！📌"

                unique_nonempty = []
                for c_item in (cands or []):
                    cs_item = str(c_item or "").strip()
                    if cs_item and cs_item not in unique_nonempty:
                        unique_nonempty.append(cs_item)
                if eff_ft_mode == "random" and unique_nonempty:
                    raw_msg = random.choice(unique_nonempty)
                    db_mgr.set_meta(f"last_used_template_{kind}", raw_msg)
                else:
                    raw_msg = pick_next_template(kind, cands, default_tpl)
                formatted_msg = format_template_message(raw_msg, resolved_disp, target_screen_name, preserve_unresolved=True)

                if sg_duplicate_guard and recent_sent_list:
                    sim_val, _ = _find_max_similarity(formatted_msg, recent_sent_list)
                    if sim_val >= 0.78:
                        unique_tpls = [str(c or "").strip() for c in (cands or []) if str(c or "").strip()]
                        if len(unique_tpls) > 1:
                            scored_tpls = []
                            for t_cand in unique_tpls:
                                f_cand = format_template_message(t_cand, resolved_disp, target_screen_name, preserve_unresolved=True)
                                t_sim, _ = _find_max_similarity(f_cand, recent_sent_list)
                                scored_tpls.append((t_sim, t_cand, f_cand))
                            scored_tpls.sort(key=lambda x: x[0])
                            if scored_tpls[0][0] < sim_val:
                                sim_val, raw_msg, formatted_msg = scored_tpls[0]
                                db_mgr.set_meta(f"last_used_template_{kind}", raw_msg)
                        if sim_val >= 0.78:
                            varied_tpl = apply_natural_text_variation(formatted_msg, recent_sent_list)
                            if varied_tpl and varied_tpl != formatted_msg:
                                new_sim, _ = _find_max_similarity(varied_tpl, recent_sent_list)
                                log(f"   🔀 [定型文重複回避] 類似度 {sim_val:.2f} → {new_sim:.2f} に自然バリエーションを適用しました")
                                formatted_msg = varied_tpl
                return formatted_msg

            # 単一アクションをターゲット1件に実行
            def execute_single_action_on_target(act_key: str, target_item: dict, target_idx: int, total_in_mode: int, current_success_count: int, target_batch_goal: int, use_ai: bool = False, do_like: bool = False, do_follow: bool = False) -> tuple[bool, str]:
                nonlocal processed_count
                check_pause_state(f"{act_key.upper()} ターゲット [{target_idx}/{total_in_mode}] 実行前")
                target_screen_name = normalize_screen_name(target_item.get("アカウント名") or target_item.get("ターゲットURL") or target_item.get("ユーザー名") or "")
                if not target_screen_name:
                    return False, "INVALID_TARGET"

                target_tweet_url = str(target_item.get("ツイートURL") or target_item.get("tweet_url") or "").strip()
                raw_target_url = str(target_item.get("ターゲットURL") or target_item.get("url") or "").strip()
                if not target_tweet_url and "/status/" in raw_target_url:
                    target_tweet_url = raw_target_url
                target_tweet_url = normalize_tweet_url(target_tweet_url) or target_tweet_url

                raw_acc_entry = str(target_item.get("アカウント名") or "").strip()
                excel_disp = str(target_item.get("表示名") or target_item.get("お名前") or target_item.get("名前") or target_item.get("display_name") or "").strip()
                if not excel_disp and raw_acc_entry and not raw_acc_entry.startswith("@") and normalize_screen_name(raw_acc_entry).lower() != target_screen_name.lower():
                    excel_disp = raw_acc_entry

                target_display_name = excel_disp

                def get_target_name() -> str:
                    nonlocal target_display_name
                    if not target_display_name:
                        try:
                            p_name = browser_ctrl.get_profile_display_name(target_screen_name)
                            if p_name and p_name.lstrip("@").lower() != target_screen_name.lower():
                                target_display_name = p_name
                                log(f"   👤 [アカウント名取得] 表示名: 「{target_display_name}」 (ID: @{target_screen_name})")
                        except Exception:
                            pass
                    return target_display_name

                db_action_type = db_action_map.get(act_key, act_key.upper())
                is_url_scoped_action = db_action_type in ("REPLY", "QUOTE", "LIKE")

                if db_mgr.is_user_unavailable(target_screen_name):
                    log(f"   ⏩ [{db_action_type}] @{target_screen_name} は凍結・存在しない(削除済み)アカウントとして共通ブラックリスト登録済みのためページを開かず0秒でスキップ")
                    return False, "UNAVAILABLE_USER"

                if (db_action_type, target_screen_name.lower()) in session_skipped_targets:
                    log(f"   ⏩ [{db_action_type}] @{target_screen_name} は本セッション内でスキップ済みのため0秒で除外します")
                    return False, "ALREADY_REGISTERED"

                if db_action_type == "FOLLOW" and target_screen_name.lower() in session_followed_users:
                    log(f"   ⏩ [{db_action_type}] @{target_screen_name} は本セッション内でフォロー済みのためスキップ")
                    return False, "ALREADY_REGISTERED"

                if db_action_type == "LIKE" and target_tweet_url and (normalize_tweet_url(target_tweet_url) or target_tweet_url).lower() in session_liked_urls:
                    log(f"   ⏩ [{db_action_type}] 取得ポスト ({target_tweet_url}) は本セッション内でいいね済みのためスキップ")
                    return False, "ALREADY_REGISTERED"

                if is_url_scoped_action:
                    if target_tweet_url and "/status/" in target_tweet_url:
                        if db_mgr.is_registered_in_db(target_screen_name, action_type=db_action_type, target_url=target_tweet_url):
                            log(f"   ⏩ [{db_action_type}] 取得ポスト ({target_tweet_url}) はDB登録済みのためスキップ")
                            return False, "ALREADY_REGISTERED"
                else:
                    if db_mgr.is_registered_in_db(target_screen_name, action_type=db_action_type):
                        log(f"   ⏩ [{db_action_type}] @{target_screen_name} はDB登録済みのためスキップ")
                        return False, "ALREADY_REGISTERED"

                skip_db_tag = "DB登録あり" if record_db_on_skip else "DB登録なし"
                skip_wait_tag = f"待機:{skip_wait_min_min:g}〜{skip_wait_max_min:g}分" if skip_wait_max_min > 0.0 else "待機なし"

                target_source = str(target_item.get("取得元") or "").strip()
                src_tag = f" [取得元: {target_source}]" if target_source else ""
                log("")
                if target_tweet_url:
                    log(f"🎯 [{act_key.upper()} {target_idx}/{total_in_mode}] ターゲット: @{target_screen_name} (取得ツイート: {target_tweet_url}){src_tag} 実行開始 (成功: {current_success_count}/{target_batch_goal}件)...")
                else:
                    log(f"🎯 [{act_key.upper()} {target_idx}/{total_in_mode}] ターゲット: @{target_screen_name}{src_tag} 実行開始 (成功: {current_success_count}/{target_batch_goal}件)...")

                browser_ctrl.ensure_page()

                # ユーザー名のみ登録（ツイートURL未指定）の場合、最新ポストURLを取得してURL単位DBで重複判定する
                if is_url_scoped_action and (not target_tweet_url or "/status/" not in target_tweet_url):
                    try:
                        fetched_u, fetched_txt = browser_ctrl.get_latest_tweet_info(target_screen_name)
                        unavail_reason = getattr(browser_ctrl, "last_unavailable_reason", "")
                        if unavail_reason:
                            log(f"   🚫 [{db_action_type}] @{target_screen_name} は {unavail_reason} のため共通ブラックリストへ登録してスキップ")
                            db_mgr.record_sent(target_screen_name, account_id, db_action_type, "SUSPENDED", unavail_reason, target_url=target_tweet_url)
                            return False, "SUSPENDED"
                        if fetched_u:
                            target_tweet_url = normalize_tweet_url(fetched_u) or fetched_u
                            if fetched_txt and not target_item.get("ツイート本文"):
                                target_item["ツイート本文"] = fetched_txt
                            fetched_media = str(getattr(browser_ctrl, "last_fetched_media_info", "") or "").strip()
                            if fetched_media and not target_item.get("添付情報"):
                                target_item["添付情報"] = fetched_media
                            if db_action_type == "LIKE" and target_tweet_url.lower() in session_liked_urls:
                                log(f"   ⏩ [{db_action_type}] @{target_screen_name} の最新ポスト ({target_tweet_url}) は本セッション内でいいね済みのためスキップ")
                                return False, "ALREADY_REGISTERED"
                            if db_mgr.is_registered_in_db(target_screen_name, action_type=db_action_type, target_url=target_tweet_url):
                                log(f"   ⏩ [{db_action_type}] @{target_screen_name} の最新ポスト ({target_tweet_url}) はDB登録済みのためスキップ")
                                return False, "ALREADY_REGISTERED"
                    except Exception:
                        pass

                # --- ターゲット自動選別（2段階フィルタ: NGワード即除外 + プロフィール・直近投稿AI判定）---
                if tf_mode != "off":
                    session_screened_users.add(target_screen_name.lower())
                    scr_cache_key = target_screen_name.lower()
                    t_body = str(target_item.get("ツイート本文") or target_item.get("tweet_text") or "").strip()
                    p_body = str(target_item.get("親ツイート本文") or target_item.get("parent_tweet_text") or "").strip()
                    prof_txt = str(target_item.get("プロフィール") or target_item.get("プロフィール情報") or target_item.get("profile_info") or "").strip()
                    recent_posts_list = list(target_item.get("直近ポスト") or [])

                    # 既に同アカウント内の同じ選別条件で選別済みなら結果を再利用
                    eff_scr_cache_key = (scr_cache_key, active_filter_signature)
                    cached_dec = session_filter_decisions.get(eff_scr_cache_key)
                    if cached_dec is not None:
                        c_pass, c_rsn, c_err = cached_dec
                        if not c_pass:
                            c_stat = "AI_ERROR_SKIP" if c_err else "SKIPPED_AI_FILTER"
                            log(f"   ⏭️ [選別キャッシュ除外] @{target_screen_name}: {c_rsn}（{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, scr_cache_key))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, db_action_type, c_stat, f"AI選別除外:{c_rsn[:40]}", target_url=target_tweet_url)
                            return False, c_stat
                        filter_reason = c_rsn
                    else:
                        # 第1段階: 既知の投稿本文・表示名でNGワード高速判定 (0秒・AI消費ゼロ)
                        hit_ng1 = match_fast_ng_word(target_screen_name, target_display_name, t_body, p_body, prof_txt)
                        if hit_ng1:
                            log(f"   ⏭️ [第1段階・NGワード除外] @{target_screen_name}: NGワード「{hit_ng1}」を含むためAI判定せずスキップ（{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, scr_cache_key))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, db_action_type, "SKIPPED_NG_WORD", f"NGワード除外:{hit_ng1[:30]}", target_url=target_tweet_url)
                            if tf_mode != "extract_only":
                                config_mgr.update_target_status(target_screen_name, f"NGワード除外({hit_ng1[:15]})", target_path_override=acc_target_path)
                            session_filter_decisions[eff_scr_cache_key] = (False, f"NGワード:{hit_ng1}", False)
                            return False, "SKIPPED_NG_WORD"

                        # 第2段階用情報収集: プロフィール自己紹介＋直近10件のポストを取得 (自然な閲覧スクロール付き)
                        if tf_fetch_profile:
                            try:
                                snap = browser_ctrl.get_profile_snapshot(target_screen_name, allow_navigate=True, max_recent_posts=10, scroll_view=True)
                                if isinstance(snap, dict):
                                    snap_unavail = str(snap.get("unavailable_reason") or "").strip()
                                    if snap_unavail:
                                        log(f"   🚫 [選別除外/{snap_unavail}] @{target_screen_name} は利用不可のためブラックリスト登録してスキップ")
                                        db_mgr.record_sent(target_screen_name, account_id, db_action_type, "SUSPENDED", snap_unavail, target_url=target_tweet_url)
                                        session_filter_decisions[eff_scr_cache_key] = (False, snap_unavail, False)
                                        return False, "SUSPENDED"
                                    if not target_display_name and snap.get("display_name"):
                                        target_display_name = str(snap.get("display_name")).strip()
                                    if snap.get("profile_info"):
                                        prof_txt = str(snap.get("profile_info")).strip()
                                        target_item["プロフィール情報"] = prof_txt
                                    if snap.get("recent_posts"):
                                        recent_posts_list = list(snap.get("recent_posts") or [])
                                        target_item["直近ポスト"] = recent_posts_list
                                    if not t_body and snap.get("latest_tweet_text"):
                                        t_body = str(snap.get("latest_tweet_text")).strip()
                                        target_item["ツイート本文"] = t_body
                                    if not target_tweet_url and snap.get("latest_tweet_url"):
                                        target_tweet_url = str(snap.get("latest_tweet_url")).strip()
                                        target_item["ツイートURL"] = target_tweet_url
                                    if snap.get("latest_media_info") and not target_item.get("添付情報"):
                                        target_item["添付情報"] = str(snap.get("latest_media_info")).strip()
                                    if snap.get("latest_quoted_text") and not target_item.get("引用元ポスト"):
                                        target_item["引用元ポスト"] = str(snap.get("latest_quoted_text")).strip()
                            except Exception:
                                pass

                        # 第1段階（再判定）: 取得したプロフィール・直近投稿に対してもNGワードを無料チェック
                        hit_ng2 = match_fast_ng_word(target_display_name, prof_txt, "\n".join(recent_posts_list))
                        if hit_ng2:
                            log(f"   ⏭️ [第1段階・NGワード除外(プロフ/直近投稿)] @{target_screen_name}: NGワード「{hit_ng2}」を検知したためAI判定せずスキップ（{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, scr_cache_key))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, db_action_type, "SKIPPED_NG_WORD", f"プロフNG:{hit_ng2[:30]}", target_url=target_tweet_url)
                            if tf_mode != "extract_only":
                                config_mgr.update_target_status(target_screen_name, f"NGワード除外({hit_ng2[:15]})", target_path_override=acc_target_path)
                            session_filter_decisions[eff_scr_cache_key] = (False, f"プロフNG:{hit_ng2}", False)
                            return False, "SKIPPED_NG_WORD"

                        # 第2段階: 専用AIターゲット選別（OK_MATCH / SKIP）
                        try:
                            from ai_generator import AIGenerator
                            log(f"   🔎 [第2段階・AIターゲット選別中] @{target_screen_name}（プロフ{'あり' if prof_txt else 'なし'} / 直近投稿{len(recent_posts_list)}件）を判定しています...")
                            is_pass, filter_reason, is_err, used_lbl = AIGenerator.evaluate_target_match(
                                engine=session_ai_override["engine"],
                                api_key=ai_api_key,
                                target_screen_name=target_screen_name,
                                display_name=target_display_name,
                                post_url=target_tweet_url,
                                post_text=t_body,
                                parent_post_text=p_body,
                                profile_info=prof_txt,
                                recent_posts=recent_posts_list,
                                target_condition=tf_target_cond,
                                exclude_condition=tf_exclude_cond,
                                action_label="合格者抽出" if tf_mode == "extract_only" else act_key.upper(),
                                playwright=browser_ctrl.playwright,
                                page=browser_ctrl.page,
                                use_dedicated_window=ai_dedicated_window,
                                base_dir=base_dir,
                                slot_id=active_slot,
                                headless=eff_headless_mode,
                                model_name=session_ai_override["model"],
                                fallback_spec=ai_fallback_models,
                                logger=log,
                                max_same_ai_attempts=eff_same_ai_attempts,
                            )
                            if not is_err:
                                _promote_session_ai_if_switched(used_lbl, "screening")
                        except Exception as scr_err:
                            is_pass, filter_reason, is_err, used_lbl = False, f"AI選別例外のため安全スキップ ({scr_err})", True, "error"
                        if not eff_headless_mode:
                            try:
                                browser_ctrl.activate_window(force=True)
                                time.sleep(0.55)
                            except Exception:
                                pass

                        session_filter_decisions[eff_scr_cache_key] = (is_pass, filter_reason, is_err)
                        if not is_pass:
                            db_stat = "AI_ERROR_SKIP" if is_err else "SKIPPED_AI_FILTER"
                            log(f"   ⏭️ [第2段階・AI選別除外/{used_lbl}] @{target_screen_name}: {filter_reason}（{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, scr_cache_key))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, db_action_type, db_stat, f"AI選別除外:{filter_reason[:40]}", target_url=target_tweet_url)
                            if tf_mode != "extract_only":
                                config_mgr.update_target_status(target_screen_name, f"AI選別除外({filter_reason[:20]})", target_path_override=acc_target_path)
                            return False, db_stat

                        log(f"   ✅ [第2段階・AI選別合格/{used_lbl}] @{target_screen_name}: {filter_reason}")

                    # モード2（合格者抽出のみ）: 送信はせず「ターゲット履歴」へ未送信として保存（DBには送信済み記録を残さない）
                    if tf_mode == "extract_only":
                        ext_key = target_screen_name.lower()
                        if ext_key in extracted_session_keys:
                            log(f"   ⏩ [合格者抽出重複] @{target_screen_name} は本セッションで抽出済みのためスキップ")
                            return False, "ALREADY_EXTRACTED"
                        added_ok, add_msg = config_mgr.append_filtered_target(
                            target_screen_name,
                            target_url=target_tweet_url or f"https://x.com/{target_screen_name}",
                            source_label=str(target_item.get("取得元") or act_key),
                            reason=filter_reason,
                            profile_info=prof_txt,
                            target_path_override=acc_target_path,
                            display_name=target_display_name,
                        )
                        extracted_session_keys.add(ext_key)
                        if added_ok:
                            log(f"   📥 [合格者抽出保存] @{target_screen_name} を「{os.path.basename(acc_target_path)}」の「ターゲット履歴」シート（未送信）へ追加しました")
                            processed_count += 1
                            return True, "EXTRACTED"
                        if add_msg == "ALREADY_IN_SHEET":
                            log(f"   ⏩ [合格者抽出重複] @{target_screen_name} は既にシートに登録済みのためスキップ")
                            return False, "ALREADY_IN_SHEET"
                        log(f"   ⚠️ [合格者抽出保存失敗] @{target_screen_name}: {add_msg}")
                        return False, f"EXTRACT_ERR:{add_msg}"

                    # モード1（判定して実行）: 合格したターゲットのみ履歴シートへ反映して実行へ進む
                    try:
                        config_mgr.append_discovered_target(
                            target_screen_name,
                            str(target_item.get("取得元") or act_key),
                            target_path_override=acc_target_path,
                            tweet_url=target_tweet_url,
                            display_name=target_display_name,
                        )
                    except Exception:
                        pass

                def run_paired_like_and_follow():
                    if db_mgr.is_user_unavailable(target_screen_name):
                        log(f"   ⏩ [連動] @{target_screen_name} は凍結・存在しないアカウントのため連動処理をスキップ")
                        return
                    if do_like:
                        try:
                            like_url = normalize_tweet_url(getattr(browser_ctrl, "last_acted_tweet_url", "") or target_tweet_url) or target_tweet_url
                            if not like_url or "/status/" not in like_url:
                                try:
                                    f_like_u, _ = browser_ctrl.get_latest_tweet_info(target_screen_name)
                                    if getattr(browser_ctrl, "last_unavailable_reason", ""):
                                        db_mgr.record_sent(target_screen_name, account_id, "LIKE", "SUSPENDED", browser_ctrl.last_unavailable_reason)
                                        return
                                    if f_like_u:
                                        like_url = normalize_tweet_url(f_like_u) or f_like_u
                                except Exception:
                                    pass
                            like_url_key = (normalize_tweet_url(like_url) or like_url or "").strip().lower()
                            if like_url_key and like_url_key in session_liked_urls:
                                log(f"   ⏩ [連動いいね] 対象ポスト ({like_url}) は本セッション内でいいね済みのためスキップ")
                            elif like_url and "/status/" in like_url and db_mgr.is_already_sent(target_screen_name, action_type="LIKE", target_url=like_url):
                                session_liked_urls.add(like_url_key)
                                log(f"   ⏩ [連動いいね] 対象ポスト ({like_url}) は過去にいいね済みのためスキップ")
                            else:
                                check_pause_state(f"連動いいね @{target_screen_name} 実行前")
                                browser_ctrl.activate_window(force=True)
                                l_st, l_det = browser_ctrl.like_recent_post(target_screen_name, tweet_url=like_url)
                                log(f"   ❤️ [連動いいね結果] {l_st} ({l_det})")
                                eff_like_url = normalize_tweet_url(getattr(browser_ctrl, "last_acted_tweet_url", "") or like_url) or like_url
                                eff_like_key = (eff_like_url or "").strip().lower()
                                if l_st in ("SUCCESS", "ALREADY_LIKED") and eff_like_key:
                                    session_liked_urls.add(eff_like_key)
                                db_mgr.record_sent(target_screen_name, account_id, "LIKE", l_st, l_det, target_url=eff_like_url)
                                if l_st == "SUCCESS":
                                    enqueue_delete_if_applicable("LIKE", target_screen_name, target_url=eff_like_url)
                                trigger_rate_limit_abort_if_needed(l_st, l_det, "連動いいね")
                        except RateLimitCooldownAbort:
                            raise
                        except Exception as l_err:
                            log(f"   ⚠️ [連動いいね通知] @{target_screen_name} のいいね実行中にエラー: {l_err}")
                    if do_follow and not db_mgr.is_user_unavailable(target_screen_name):
                        try:
                            f_user_key = target_screen_name.lower()
                            if f_user_key in session_followed_users:
                                log(f"   ⏩ [連動フォロー] @{target_screen_name} は本セッション内でフォロー済みのためスキップ")
                            elif db_mgr.is_already_sent(target_screen_name, action_type="FOLLOW"):
                                session_followed_users.add(f_user_key)
                                log(f"   ⏩ [連動フォロー] @{target_screen_name} は過去にフォロー済みのためスキップ")
                            else:
                                check_pause_state(f"連動フォロー @{target_screen_name} 実行前")
                                browser_ctrl.activate_window(force=True)
                                f_st, f_det = browser_ctrl.follow_user(target_screen_name)
                                log(f"   👤 [連動フォロー結果] {f_st} ({f_det})")
                                if f_st in ("SUCCESS", "ALREADY_FOLLOWING"):
                                    session_followed_users.add(f_user_key)
                                db_mgr.record_sent(target_screen_name, account_id, "FOLLOW", f_st, f_det)
                                if f_st == "SUCCESS":
                                    enqueue_delete_if_applicable("FOLLOW", target_screen_name)
                                trigger_rate_limit_abort_if_needed(f_st, f_det, "連動フォロー")
                        except RateLimitCooldownAbort:
                            raise
                        except Exception as f_err:
                            log(f"   ⚠️ [連動フォロー通知] @{target_screen_name} のフォロー実行中にエラー: {f_err}")

                try:
                    if act_key == "follow":
                        browser_ctrl.activate_window(force=True)
                        st, det = browser_ctrl.follow_user(target_screen_name)
                        log(f"   👤 [フォロー結果] {st} ({det})")
                        get_target_name()
                        if st in ("SUCCESS", "ALREADY_FOLLOWING"):
                            session_followed_users.add(target_screen_name.lower())
                        db_mgr.record_sent(target_screen_name, account_id, "FOLLOW", st, det, target_url=target_tweet_url)
                        if st == "SUCCESS":
                            enqueue_delete_if_applicable("FOLLOW", target_screen_name, target_url=target_tweet_url)
                        status_label = "フォロー済" if st in ["SUCCESS", "ALREADY_FOLLOWING"] else f"フォロー:{st}"
                        config_mgr.update_target_status(target_screen_name, status_label, target_path_override=acc_target_path)
                        trigger_rate_limit_abort_if_needed(st, det, "FOLLOW")
                        if st in ["SUCCESS", "ALREADY_FOLLOWING"]:
                            processed_count += 1
                            return True, "SUCCESS"
                        if st == "FAILED":
                            browser_ctrl.capture_error_screenshot("follow_failed", clean_account_id, target_screen_name)
                        return False, st

                    elif act_key == "like":
                        browser_ctrl.activate_window(force=True)
                        st, det = browser_ctrl.like_recent_post(target_screen_name, tweet_url=target_tweet_url)
                        log(f"   ❤️ [いいね結果] {st} ({det})")
                        get_target_name()
                        eff_like_url = normalize_tweet_url(getattr(browser_ctrl, "last_acted_tweet_url", "") or target_tweet_url) or target_tweet_url
                        if st in ("SUCCESS", "ALREADY_LIKED") and eff_like_url:
                            session_liked_urls.add(eff_like_url.lower())
                        db_mgr.record_sent(target_screen_name, account_id, "LIKE", st, det, target_url=eff_like_url)
                        if st == "SUCCESS":
                            enqueue_delete_if_applicable("LIKE", target_screen_name, target_url=eff_like_url)
                        status_label = "いいね済" if st in ["SUCCESS", "ALREADY_LIKED"] else f"いいね:{st}"
                        config_mgr.update_target_status(target_screen_name, status_label, target_path_override=acc_target_path)
                        trigger_rate_limit_abort_if_needed(st, det, "LIKE")
                        if st in ["SUCCESS", "ALREADY_LIKED"]:
                            processed_count += 1
                            return True, "SUCCESS"
                        if st == "FAILED":
                            browser_ctrl.capture_error_screenshot("like_failed", clean_account_id, target_screen_name)
                        return False, st

                    elif act_key in ["reply", "reply_ai"]:
                        resolved_disp = get_target_name()
                        target_tweet_text = str(target_item.get("ツイート本文") or target_item.get("tweet_text") or "").strip()
                        target_parent_text = str(target_item.get("親ツイート本文") or target_item.get("parent_tweet_text") or "").strip()
                        target_media_info = str(target_item.get("添付情報") or target_item.get("画像情報") or target_item.get("media_info") or "").strip()
                        target_profile_info = str(target_item.get("プロフィール") or target_item.get("プロフィール情報") or target_item.get("profile_info") or "").strip()
                        target_recent_posts = list(target_item.get("直近ポスト") or target_item.get("recent_posts") or [])
                        target_quoted_text = str(target_item.get("引用元ポスト") or target_item.get("quoted_text") or "").strip()
                        is_rep_tgt = bool(target_item.get("is_reply", False)) or target_tweet_text.lstrip().startswith("@")
                        gen_meta = {"gen_mode": "AI" if use_ai else "固定", "ai_label": ""}
                        rep_msg = generate_ai_or_template_text("reply", target_screen_name, resolved_disp, target_tweet_url, use_ai=use_ai, cached_tweet_text=target_tweet_text, cached_parent_text=target_parent_text, is_reply_target=is_rep_tgt, cached_media_info=target_media_info, cached_profile_info=target_profile_info, cached_recent_posts=target_recent_posts, cached_quoted_text=target_quoted_text, meta_out=gen_meta)
                        if rep_msg and rep_msg.startswith("__AI_UNAVAILABLE__:"):
                            config_mgr.update_target_status(target_screen_name, "アカウント凍結/削除済み", target_path_override=acc_target_path)
                            return False, "SUSPENDED"
                        if not rep_msg or not rep_msg.strip() or rep_msg.startswith("__AI_SKIP_RULE__:"):
                            skip_reason = rep_msg.split(":", 1)[1].strip() if ":" in (rep_msg or "") else "空欄/出力ルール対象外"
                            skip_stat = "AI_ERROR_SKIP" if "誤爆防止" in skip_reason else "SKIPPED_AI_RULE"
                            log(f"   ⏭️ [リプライスキップ] @{target_screen_name}: AIが「{skip_reason}」と判定したため投稿を中止します（連動処理もスキップ・{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, target_screen_name.lower()))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, "REPLY", skip_stat, f"AIスキップ:{skip_reason[:40]}", target_url=target_tweet_url)
                            config_mgr.update_target_status(target_screen_name, f"AIスキップ({skip_reason[:20]})", target_path_override=acc_target_path)
                            return False, skip_stat
                        preview_name = resolved_disp or "相手のアカウント名"
                        preview_log = format_template_message(rep_msg, preview_name, target_screen_name, preserve_unresolved=False)
                        log(f"   💬 [リプライ送信中] 「{preview_log[:35]}...」")
                        browser_ctrl.activate_window(force=True)
                        st, det = browser_ctrl.send_reply(target_screen_name, rep_msg, tweet_url=target_tweet_url)
                        log(f"   💬 [リプライ結果] {st} ({det})")
                        eff_rep_url = normalize_tweet_url(getattr(browser_ctrl, "last_acted_tweet_url", "") or target_tweet_url) or target_tweet_url
                        own_rep_url = normalize_tweet_url(getattr(browser_ctrl, "last_created_post_url", "") or "")
                        if eff_rep_url:
                            target_tweet_url = eff_rep_url
                        db_src_type = "ai" if gen_meta.get("gen_mode") == "AI" else "fixed"
                        db_mgr.record_sent(target_screen_name, account_id, "REPLY", st, rep_msg[:40] if st == "SUCCESS" else det, target_url=eff_rep_url, source_type=db_src_type)
                        if st == "SUCCESS":
                            sent_resolved = format_template_message(rep_msg, resolved_disp or target_screen_name, target_screen_name, preserve_unresolved=False)
                            try:
                                db_mgr.record_sent_message_text(clean_account_id, "REPLY", sent_resolved)
                            except Exception:
                                pass
                            enqueue_delete_if_applicable("REPLY", target_screen_name, target_url=eff_rep_url, own_post_url=own_rep_url, snippet=preview_log[:120])
                            try:
                                config_mgr.append_sent_log(
                                    target_path_override=acc_target_path,
                                    action_type="リプライ",
                                    target_id=target_screen_name,
                                    target_url=eff_rep_url,
                                    sent_text=sent_resolved,
                                    gen_mode="AI生成" if db_src_type == "ai" else "固定文章",
                                    ai_label=gen_meta.get("ai_label", ""),
                                    result="SUCCESS",
                                    memo=cur_action_memo,
                                    scheduled_delete_at="",
                                )
                            except Exception:
                                pass
                        status_label = "リプライ完了" if st == "SUCCESS" else f"リプライ:{st}"
                        config_mgr.update_target_status(target_screen_name, status_label, target_path_override=acc_target_path)
                        trigger_rate_limit_abort_if_needed(st, det, "REPLY")
                        if st == "SUCCESS":
                            run_paired_like_and_follow()
                            processed_count += 1
                            return True, "SUCCESS"
                        if st == "FAILED":
                            browser_ctrl.capture_error_screenshot("reply_failed", clean_account_id, target_screen_name)
                        return False, st

                    elif act_key == "dm":
                        resolved_disp = get_target_name()
                        dm_msg = str(target_item.get("個別メッセージ") or "").strip()
                        gen_meta = {"gen_mode": "固定", "ai_label": ""}
                        if not dm_msg:
                            target_tweet_text = str(target_item.get("ツイート本文") or target_item.get("tweet_text") or "").strip()
                            target_parent_text = str(target_item.get("親ツイート本文") or target_item.get("parent_tweet_text") or "").strip()
                            target_media_info = str(target_item.get("添付情報") or target_item.get("画像情報") or target_item.get("media_info") or "").strip()
                            target_profile_info = str(target_item.get("プロフィール") or target_item.get("プロフィール情報") or target_item.get("profile_info") or "").strip()
                            target_recent_posts = list(target_item.get("直近ポスト") or target_item.get("recent_posts") or [])
                            target_quoted_text = str(target_item.get("引用元ポスト") or target_item.get("quoted_text") or "").strip()
                            is_rep_tgt = bool(target_item.get("is_reply", False)) or target_tweet_text.lstrip().startswith("@")
                            gen_meta = {"gen_mode": "AI" if use_ai else "固定", "ai_label": ""}
                            dm_msg = generate_ai_or_template_text("dm", target_screen_name, resolved_disp, target_tweet_url, use_ai=use_ai, cached_tweet_text=target_tweet_text, cached_parent_text=target_parent_text, is_reply_target=is_rep_tgt, cached_media_info=target_media_info, cached_profile_info=target_profile_info, cached_recent_posts=target_recent_posts, cached_quoted_text=target_quoted_text, meta_out=gen_meta)
                            if dm_msg and dm_msg.startswith("__AI_UNAVAILABLE__:"):
                                config_mgr.update_target_status(target_screen_name, "アカウント凍結/削除済み", target_path_override=acc_target_path)
                                return False, "SUSPENDED"
                            if not dm_msg or not dm_msg.strip() or dm_msg.startswith("__AI_SKIP_RULE__:"):
                                skip_reason = dm_msg.split(":", 1)[1].strip() if ":" in (dm_msg or "") else "空欄/出力ルール対象外"
                                skip_stat = "AI_ERROR_SKIP" if "誤爆防止" in skip_reason else "SKIPPED_AI_RULE"
                                log(f"   ⏭️ [DMスキップ] @{target_screen_name}: AIが「{skip_reason}」と判定したためDM送信を中止します（連動処理もスキップ・{skip_db_tag}・{skip_wait_tag}）")
                                session_skipped_targets.add((db_action_type, target_screen_name.lower()))
                                if record_db_on_skip:
                                    db_mgr.record_sent(target_screen_name, account_id, "DM", skip_stat, f"AIスキップ:{skip_reason[:40]}", target_url=target_tweet_url)
                                config_mgr.update_target_status(target_screen_name, f"AIスキップ({skip_reason[:20]})", target_path_override=acc_target_path)
                                return False, skip_stat

                        dm_msg = format_template_message(dm_msg, resolved_disp, target_screen_name, preserve_unresolved=True)
                        preview_name = resolved_disp or "相手のアカウント名"
                        preview_log = format_template_message(dm_msg, preview_name, target_screen_name, preserve_unresolved=False)
                        log(f"   ✉️ [DM送信中] 「{preview_log[:35]}...」")
                        effective_pass = dm_passcode or browser_ctrl.current_passcode
                        if effective_pass:
                            log(f"      🔑 登録済みDMパスコード (**** {len(effective_pass)}桁) を適用して暗号化解除・送信を実行します")
                        browser_ctrl.activate_window(force=True)
                        st, det = browser_ctrl.send_direct_message(target_screen_name, dm_msg, passcode=effective_pass)
                        log(f"   ✉️ [DM結果] {st} ({det})")

                        db_src_type = "ai" if gen_meta.get("gen_mode") == "AI" else "fixed"
                        if st == "SUCCESS":
                            db_mgr.record_sent(target_screen_name, account_id, "DM", st, dm_msg[:40], target_url=target_tweet_url, source_type=db_src_type)
                            sent_resolved = format_template_message(dm_msg, resolved_disp or target_screen_name, target_screen_name, preserve_unresolved=False)
                            try:
                                db_mgr.record_sent_message_text(clean_account_id, "DM", sent_resolved)
                            except Exception:
                                pass
                            try:
                                config_mgr.append_sent_log(
                                    target_path_override=acc_target_path,
                                    action_type="DM",
                                    target_id=target_screen_name,
                                    target_url=target_tweet_url or f"https://x.com/{target_screen_name}",
                                    sent_text=sent_resolved,
                                    gen_mode="AI生成" if db_src_type == "ai" else "固定文章",
                                    ai_label=gen_meta.get("ai_label", ""),
                                    result="SUCCESS",
                                    memo=cur_action_memo,
                                )
                            except Exception:
                                pass
                            config_mgr.update_target_status(target_screen_name, "DM送信完了", target_path_override=acc_target_path)
                            trigger_rate_limit_abort_if_needed(st, det, "DM")
                            run_paired_like_and_follow()
                            processed_count += 1
                            return True, "SUCCESS"
                        elif st in ["INBOX_CLOSED", "DM_REJECTED", "LOCKED_ACCOUNT", "SUSPENDED"]:
                            db_mgr.record_sent(target_screen_name, account_id, "DM", st, det, target_url=target_tweet_url, source_type=db_src_type)
                            session_skipped_targets.add((db_action_type, target_screen_name.lower()))
                            is_inbox_closed = (st == "INBOX_CLOSED") or ("受信トレイ" in det) or ("Xナンバー" in det)
                            is_verified_only = ("認証" in det) or ("Plus" in det)
                            status_label = (
                                "アカウント凍結/削除済み"
                                if st == "SUSPENDED"
                                else ("受信トレイ閉鎖(DM不可)" if is_inbox_closed else ("認証限定(DM不可)" if is_verified_only else f"DMスキップ({det})"))
                            )
                            config_mgr.update_target_status(target_screen_name, status_label, target_path_override=acc_target_path)
                            trigger_rate_limit_abort_if_needed(st, det, "DM")
                            log(f"   ⏩ 【送信カウント除外・DB登録・待機なし次へ】@{target_screen_name} は送信不可（{det}）のためDB登録のみ行い、待機なしで次のターゲットへ進みます（現在の成功: {current_success_count}/{target_batch_goal}件）")
                            return False, "SUSPENDED" if st == "SUSPENDED" else "SKIPPED_INBOX_CLOSED"
                        else:
                            db_mgr.record_sent(target_screen_name, account_id, "DM", st, det, target_url=target_tweet_url, source_type=db_src_type)
                            config_mgr.update_target_status(target_screen_name, f"DMエラー({det})", target_path_override=acc_target_path)
                            trigger_rate_limit_abort_if_needed(st, det, "DM")
                            browser_ctrl.capture_error_screenshot("dm_failed", clean_account_id, target_screen_name)
                            return False, st

                    elif act_key in ["quote", "quote_ai"]:
                        resolved_disp = get_target_name()
                        target_tweet_text = str(target_item.get("ツイート本文") or target_item.get("tweet_text") or "").strip()
                        target_parent_text = str(target_item.get("親ツイート本文") or target_item.get("parent_tweet_text") or "").strip()
                        target_media_info = str(target_item.get("添付情報") or target_item.get("画像情報") or target_item.get("media_info") or "").strip()
                        target_profile_info = str(target_item.get("プロフィール") or target_item.get("プロフィール情報") or target_item.get("profile_info") or "").strip()
                        target_recent_posts = list(target_item.get("直近ポスト") or target_item.get("recent_posts") or [])
                        target_quoted_text = str(target_item.get("引用元ポスト") or target_item.get("quoted_text") or "").strip()
                        is_rep_tgt = bool(target_item.get("is_reply", False)) or target_tweet_text.lstrip().startswith("@")
                        gen_meta = {"gen_mode": "AI" if use_ai else "固定", "ai_label": ""}
                        q_msg = generate_ai_or_template_text("quote", target_screen_name, resolved_disp, target_tweet_url, use_ai=use_ai, cached_tweet_text=target_tweet_text, cached_parent_text=target_parent_text, is_reply_target=is_rep_tgt, cached_media_info=target_media_info, cached_profile_info=target_profile_info, cached_recent_posts=target_recent_posts, cached_quoted_text=target_quoted_text, meta_out=gen_meta)
                        if q_msg and q_msg.startswith("__AI_UNAVAILABLE__:"):
                            config_mgr.update_target_status(target_screen_name, "アカウント凍結/削除済み", target_path_override=acc_target_path)
                            return False, "SUSPENDED"
                        if not q_msg or not q_msg.strip() or q_msg.startswith("__AI_SKIP_RULE__:"):
                            skip_reason = q_msg.split(":", 1)[1].strip() if ":" in (q_msg or "") else "空欄/出力ルール対象外"
                            skip_stat = "AI_ERROR_SKIP" if "誤爆防止" in skip_reason else "SKIPPED_AI_RULE"
                            log(f"   ⏭️ [引用RTスキップ] @{target_screen_name}: AIが「{skip_reason}」と判定したため投稿を中止します（連動処理もスキップ・{skip_db_tag}・{skip_wait_tag}）")
                            session_skipped_targets.add((db_action_type, target_screen_name.lower()))
                            if record_db_on_skip:
                                db_mgr.record_sent(target_screen_name, account_id, "QUOTE", skip_stat, f"AIスキップ:{skip_reason[:40]}", target_url=target_tweet_url)
                            config_mgr.update_target_status(target_screen_name, f"AIスキップ({skip_reason[:20]})", target_path_override=acc_target_path)
                            return False, skip_stat
                        preview_name = resolved_disp or "相手のアカウント名"
                        preview_log = format_template_message(q_msg, preview_name, target_screen_name, preserve_unresolved=False)
                        log(f"   🔁 [引用RT実行中] 「{preview_log[:35]}...」")
                        browser_ctrl.activate_window(force=True)
                        st, det = browser_ctrl.quote_tweet(target_screen_name, q_msg, tweet_url=target_tweet_url)
                        log(f"   🔁 [引用RT結果] {st} ({det})")
                        eff_quote_url = normalize_tweet_url(getattr(browser_ctrl, "last_acted_tweet_url", "") or target_tweet_url) or target_tweet_url
                        own_quote_url = normalize_tweet_url(getattr(browser_ctrl, "last_created_post_url", "") or "")
                        if eff_quote_url:
                            target_tweet_url = eff_quote_url
                        db_src_type = "ai" if gen_meta.get("gen_mode") == "AI" else "fixed"
                        db_mgr.record_sent(target_screen_name, account_id, "QUOTE", st, q_msg[:40] if st == "SUCCESS" else det, target_url=eff_quote_url, source_type=db_src_type)
                        if st == "SUCCESS":
                            sent_resolved = format_template_message(q_msg, resolved_disp or target_screen_name, target_screen_name, preserve_unresolved=False)
                            try:
                                db_mgr.record_sent_message_text(clean_account_id, "QUOTE", sent_resolved)
                            except Exception:
                                pass
                            enqueue_delete_if_applicable("QUOTE", target_screen_name, target_url=eff_quote_url, own_post_url=own_quote_url, snippet=preview_log[:120])
                            try:
                                config_mgr.append_sent_log(
                                    target_path_override=acc_target_path,
                                    action_type="引用RT",
                                    target_id=target_screen_name,
                                    target_url=eff_quote_url,
                                    sent_text=sent_resolved,
                                    gen_mode="AI生成" if db_src_type == "ai" else "固定文章",
                                    ai_label=gen_meta.get("ai_label", ""),
                                    result="SUCCESS",
                                    memo=cur_action_memo,
                                    scheduled_delete_at="",
                                )
                            except Exception:
                                pass
                        status_label = "引用RT完了" if st == "SUCCESS" else f"引用RT:{st}"
                        config_mgr.update_target_status(target_screen_name, status_label, target_path_override=acc_target_path)
                        trigger_rate_limit_abort_if_needed(st, det, "QUOTE")
                        if st == "SUCCESS":
                            run_paired_like_and_follow()
                            processed_count += 1
                            return True, "SUCCESS"
                        if st == "FAILED":
                            browser_ctrl.capture_error_screenshot("quote_failed", clean_account_id, target_screen_name)
                        return False, st

                except RateLimitCooldownAbort:
                    raise
                except Exception as target_err:
                    log(f"   ⚠️ ターゲット @{target_screen_name} の処理中にエラーが発生したためスキップします: {target_err}")
                    try:
                        browser_ctrl.capture_error_screenshot(f"{act_key}_exception", clean_account_id, target_screen_name)
                    except Exception:
                        pass
                    try:
                        config_mgr.update_target_status(target_screen_name, f"エラースキップ({target_err})", target_path_override=acc_target_path)
                    except Exception:
                        pass
                    try:
                        browser_ctrl.page.keyboard.press("Escape")
                    except Exception:
                        pass
                    return False, f"ERROR:{target_err}"

                return False, "NO_ACTION"

            class _WaitResetInterrupt(Exception):
                pass

            def wait_between_targets(wait_time: float, label_prefix: str, cur_cnt: int, goal_cnt: int, act_min: float, act_max: float, wait_kind: str = "ランダムインターバル", yield_cursor: tuple[str, int] | None = None):
                nonlocal acquired_semaphore
                # 1窓モードで他のアカウントが待機している場合、長時間待機はブラウザを閉じて他アカウントへ1窓枠を即譲歩する
                if (
                    global_max_concurrent == 1
                    and has_other_sooner_fn is not None
                    and wait_time >= 60.0
                    and has_other_sooner_fn(time.time() + wait_time)
                ):
                    r_act, r_mode = yield_cursor if yield_cursor else ("", 0)
                    log(
                        f"🤝 【1窓ローテ自動譲歩】@{clean_account_id} は [{label_prefix}] の待機時間（{wait_time:.1f}秒 / {wait_kind}）の間、"
                        f"他アカウントを先に動かすためここで一時終了します（待機完了後に続きから再開）。"
                    )
                    raise OneWindowYieldToOtherAccount(wait_time, resume_act_key=r_act, resume_mode_idx=r_mode, reason=wait_kind)

                log(f"☕ [{label_prefix}] 次のターゲットまで {wait_time:.1f} 秒待機します（{wait_kind} {act_min:.0f}秒〜{act_max:.0f}秒 / 進捗: {cur_cnt}/{goal_cnt}件）...")
                start_wait = time.time()
                account_pending_waits[clean_account_id] = {
                    "wake_at": start_wait + wait_time,
                    "started_at": start_wait,
                    "wait_kind": wait_kind,
                    "label_prefix": label_prefix,
                    "min_sec": float(act_min),
                    "max_sec": float(act_max),
                    "cur_cnt": int(cur_cnt),
                    "goal_cnt": int(goal_cnt),
                }
                persist_recovery_checkpoint(base_dir, cycle_count, account_ready_times, active_account_id=clean_account_id)

                close_threshold = 60.0 if low_spec_mode else 300.0
                yield_threshold = 15.0
                has_other_accounts_waiting = (total_acc_count > global_max_concurrent) or (slot_waiters_count > 0)
                yield_slot_during_wait = (
                    (slot_semaphore is not None)
                    and acquired_semaphore
                    and (wait_time >= yield_threshold)
                    and (has_other_accounts_waiting or wait_time >= close_threshold)
                )
                close_during_wait = (wait_time >= close_threshold) or yield_slot_during_wait
                if close_during_wait:
                    if yield_slot_during_wait:
                        log(f"🤝 [待機中・window枠譲渡] 待機時間（{wait_time:.1f}秒）中に他アカウントへwindow枠を譲るため、ブラウザを一時終了して枠を解放します...")
                    else:
                        log(f"🚪 [{'省メモリ待機' if low_spec_mode else '超長時間待機'}] 待機時間（{wait_time:.1f}秒 >= {close_threshold:.0f}秒）のため、ブラウザウィンドウを一旦安全に閉じてメモリを解放します...")
                    try:
                        from ai_generator import AIDedicatedWindowManager
                        AIDedicatedWindowManager.close_ai_window()
                    except Exception:
                        pass
                    try:
                        browser_ctrl.close()
                    except Exception as ce:
                        log(f"   (ブラウザ一時終了通知: {ce})")
                    if yield_slot_during_wait and slot_semaphore is not None and acquired_semaphore:
                        acquired_semaphore = False
                        try:
                            slot_semaphore.release()
                            log(f"   🔓 スロット{active_slot}のwindow枠を解放しました（他アカウントが即座に利用可能）。")
                        except Exception:
                            pass

                was_reset_mid_wait = False
                try:
                    if (not close_during_wait) and (wait_time >= 8.0) and (eff_warmup_mode in ("always", "wait_only")):
                        def _warmup_stop_or_reset():
                            check_app_termination(base_dir, browser_ctrl)
                            if was_wait_reset_since(base_dir, start_wait, account_ready_times):
                                raise _WaitResetInterrupt()
                        try:
                            browser_ctrl.perform_wait_warmup(
                                deadline_ts=start_wait + wait_time,
                                account_id=clean_account_id,
                                stop_checker=_warmup_stop_or_reset,
                                pause_checker=lambda: check_pause_state("ターゲット間待機中", browser_ctrl),
                                logger=log,
                            )
                        except _WaitResetInterrupt:
                            was_reset_mid_wait = True
                            log(f"⚡ 【待機時間リセット検知】@{clean_account_id} の待機中ウォームアップを中断し、直ちに次へ進みます。")
                        except Exception as wu_err:
                            log(f"   ℹ️ 待機中ウォームアップ通知: {wu_err}")

                    while (not was_reset_mid_wait) and (time.time() - start_wait < wait_time):
                        if was_wait_reset_since(base_dir, start_wait, account_ready_times):
                            was_reset_mid_wait = True
                            log(f"⚡ 【待機時間リセット検知】@{clean_account_id} の「{wait_kind}」を解除し、直ちに次の処理を再開します。")
                            break
                        touch_runtime_activity("waiting", f"{clean_account_id}:{label_prefix}待機")
                        ctrl_ref = None if close_during_wait else browser_ctrl
                        check_app_termination(base_dir, ctrl_ref)
                        check_pause_state("ターゲット間待機中", ctrl_ref)
                        time.sleep(min(0.5, max(0.1, wait_time - (time.time() - start_wait))))
                finally:
                    account_pending_waits.pop(clean_account_id, None)
                    persist_recovery_checkpoint(base_dir, cycle_count, account_ready_times, active_account_id=clean_account_id)

                if yield_slot_during_wait and slot_semaphore is not None:
                    acquired_semaphore = acquire_slot_with_abort(slot_semaphore, clean_account_id, active_slot, reason_label="待機終了後の再開")

                if close_during_wait:
                    log("🚀 待機時間が終了しました。ブラウザウィンドウを再開して次の処理を再開します...")
                    try:
                        browser_ctrl.start()
                        browser_ctrl.ensure_page()
                    except Exception as se:
                        log(f"   ⚠️ ブラウザ再起動エラー: {se}")

                try:
                    process_due_auto_deletes("待機終了後")
                except Exception:
                    pass

            SKIP_PRECHECK_NO_WAIT_CODES = {"UNAVAILABLE_USER", "ALREADY_REGISTERED", "ALREADY_EXTRACTED", "ALREADY_IN_SHEET", "INVALID_TARGET", "SKIPPED_INBOX_CLOSED", "INBOX_CLOSED", "DM_REJECTED", "LOCKED_ACCOUNT", "SUSPENDED"}

            def wait_after_skip_if_configured(skip_code: str, label_prefix: str, cur_cnt: int, goal_cnt: int, yield_cursor: tuple[str, int] | None = None):
                if skip_code in SKIP_PRECHECK_NO_WAIT_CODES:
                    return
                if skip_wait_max_min <= 0.0:
                    return
                w_min_m = max(0.0, skip_wait_min_min)
                w_max_m = max(w_min_m, skip_wait_max_min)
                chosen_min = random.uniform(w_min_m, w_max_m)
                wait_sec = chosen_min * 60.0
                if wait_sec <= 0.05:
                    return
                log(f"⏸️ [{label_prefix}] スキップ時待機設定（{w_min_m:g}〜{w_max_m:g}分）により、約{chosen_min:.2f}分（{wait_sec:.1f}秒）待機して次へ進みます（理由: {skip_code}）")
                wait_between_targets(
                    wait_sec,
                    label_prefix,
                    cur_cnt,
                    goal_cnt,
                    w_min_m * 60.0,
                    w_max_m * 60.0,
                    wait_kind=f"スキップ時待機 {w_min_m:g}〜{w_max_m:g}分",
                    yield_cursor=yield_cursor,
                )

            total_actions_performed = 0
            actions_since_detour = 0
            next_detour_threshold = random.randint(3, 5)
            batch_cooldown_pending = None
            target_wait_pending = False
            skip_wait_pending = None

            def maybe_perform_organic_detour():
                nonlocal actions_since_detour, next_detour_threshold
                if not sg_organic_browsing:
                    return
                if actions_since_detour < next_detour_threshold:
                    return
                actions_since_detour = 0
                next_detour_threshold = random.randint(3, 5)
                try:
                    browser_ctrl.perform_organic_detour(
                        account_id=clean_account_id,
                        stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                        pause_checker=lambda: check_pause_state("寄り道閲覧中", browser_ctrl),
                        logger=log,
                    )
                    trigger_rate_limit_abort_if_needed("", "", "寄り道閲覧後")
                except RateLimitCooldownAbort:
                    raise
                except Exception as dt_err:
                    log(f"   ℹ️ [寄り道行動通知] {dt_err}")

            resume_cursor = account_resume_state.pop(clean_account_id, None)
            resume_act_key = resume_cursor[0] if (isinstance(resume_cursor, (list, tuple)) and len(resume_cursor) >= 2) else ""
            resume_mode_0idx = int(resume_cursor[1]) if (isinstance(resume_cursor, (list, tuple)) and len(resume_cursor) >= 2) else 0
            resume_act_found = False
            if resume_act_key:
                resume_act_found = any(ak == resume_act_key for ak, _, _ in active_action_jobs)
                if not resume_act_found:
                    resume_act_key = ""
                    resume_mode_0idx = 0

            saved_prog = dict(account_mode_progress.get(clean_account_id) or {})
            saved_pending_wait = account_pending_waits.pop(clean_account_id, None)
            saved_pending_wait_handled = False
            if isinstance(saved_pending_wait, dict) and float(saved_pending_wait.get("wake_at") or 0.0) > time.time():
                rem_pw = float(saved_pending_wait.get("wake_at") or 0.0) - time.time()
                pw_lbl = str(saved_pending_wait.get("label_prefix") or "前回待機")
                pw_kind = str(saved_pending_wait.get("wait_kind") or "引継ぎ待機")
                pw_min = float(saved_pending_wait.get("min_sec") or target_min_sec)
                pw_max = float(saved_pending_wait.get("max_sec") or target_max_sec)
                pw_cur = int(saved_pending_wait.get("cur_cnt") or 0)
                pw_goal = int(saved_pending_wait.get("goal_cnt") or 1)
                log(f"⏰ 【待機時間引継ぎ】@{clean_account_id} の前回途中待機（{pw_kind}）残り {rem_pw:.1f}秒 を引き継いで再開します。")
                wait_between_targets(
                    rem_pw,
                    pw_lbl,
                    pw_cur,
                    pw_goal,
                    pw_min,
                    pw_max,
                    wait_kind=f"引継ぎ:{pw_kind}",
                    yield_cursor=resume_cursor,
                )
                saved_pending_wait_handled = True

            if saved_prog:
                batch_cooldown_pending = saved_prog.get("batch_cooldown_pending")
                target_wait_pending = bool(saved_prog.get("target_wait_pending", False))
                skip_wait_pending = saved_prog.get("skip_wait_pending")
                if saved_pending_wait_handled:
                    batch_cooldown_pending = None
                    target_wait_pending = False
                    skip_wait_pending = None

            def _persist_mode_progress_snapshot(
                act_key_val: str,
                mode_0_val: int,
                b_goal: int,
                s_cnt: int,
                sent_flag: bool,
                rem_tgts: list,
                m_type_val: str = "",
            ):
                account_mode_progress[clean_account_id] = {
                    "act_key": str(act_key_val),
                    "mode_0idx": int(mode_0_val),
                    "m_type": str(m_type_val or ""),
                    "excel_fingerprint": str(acc_excel_fp or ""),
                    "batch_target_count": int(b_goal),
                    "mode_success_count": int(s_cnt),
                    "did_send_action": bool(sent_flag),
                    "remaining_targets": list(rem_tgts or [])[:100],
                    "batch_cooldown_pending": list(batch_cooldown_pending) if isinstance(batch_cooldown_pending, (list, tuple)) else batch_cooldown_pending,
                    "target_wait_pending": bool(target_wait_pending),
                    "skip_wait_pending": list(skip_wait_pending) if isinstance(skip_wait_pending, (list, tuple)) else skip_wait_pending,
                    "updated_at": time.time(),
                }
                persist_recovery_checkpoint(base_dir, cycle_count, account_ready_times, active_account_id=clean_account_id)

            def apply_domain_runtime_settings(domain_key: str, uses_ai_flag: bool = False):
                nonlocal target_mode, scroll_limit, target_read_limit, reply_url_loop_limit, reply_parent_hop_limit
                nonlocal dm_passcode, ai_engine, ai_model, ai_fallback_models, ai_dedicated_window, ai_api_key, ai_prompt_extra
                nonlocal target_min_sec, target_max_sec, min_sec, max_sec
                nonlocal tf_mode, tf_target_cond, tf_exclude_cond, tf_ng_words, tf_fetch_profile, tf_strict_no_fallback, active_filter_signature
                nonlocal skip_retry_enabled, skip_retry_count, eff_same_ai_attempts, skip_wait_min_min, skip_wait_max_min, record_db_on_skip
                nonlocal ai_output_ng_check_enabled, eff_ai_output_ng_words
                nonlocal sg_rate_limit_stop, sg_cooldown_hours, sg_organic_browsing, sg_duplicate_guard
                nonlocal cur_action_memo, cur_fixed_daily_max, cur_ai_daily_max
                nonlocal auto_delete_cfg

                dom_b = _resolve_domain_bundle(domain_key)
                prev_ai_eng = ai_engine
                prev_ai_mod = ai_model
                target_mode = dom_b["target_mode"]
                scroll_limit = dom_b["scroll_limit"]
                target_read_limit = dom_b["target_read_limit"]
                reply_url_loop_limit = dom_b["reply_url_loop_limit"]
                reply_parent_hop_limit = dom_b["reply_parent_hop_limit"]
                dm_passcode = dom_b["dm_passcode"]
                ai_engine = dom_b["ai_engine"]
                ai_model = dom_b["ai_model"]
                ai_fallback_models = dom_b["ai_fallback_models"]
                ai_dedicated_window = dom_b["ai_dedicated_window"]
                ai_api_key = dom_b["ai_api_key"]
                ai_prompt_extra = dom_b["ai_prompt"]
                target_min_sec = dom_b["target_min_sec"]
                target_max_sec = dom_b["target_max_sec"]
                min_sec, max_sec = target_min_sec, target_max_sec
                cur_action_memo = str(dom_b.get("memo", "") or "")
                cur_fixed_daily_max = int(dom_b.get("fixed_daily_max", 0) or 0)
                cur_ai_daily_max = int(dom_b.get("ai_daily_max", 0) or 0)

                tf_mode = dom_b["tf_mode"]
                tf_target_cond = dom_b["tf_target_cond"]
                tf_exclude_cond = dom_b["tf_exclude_cond"]
                tf_ng_words = dom_b["tf_ng_words"]
                tf_fetch_profile = dom_b["tf_fetch_profile"]
                tf_strict_no_fallback = dom_b["tf_strict_no_fallback"]
                active_filter_signature = dom_b["tf_signature"]

                skip_retry_enabled = dom_b["skip_retry_enabled"]
                skip_retry_count = dom_b["skip_retry_count"]
                eff_same_ai_attempts = dom_b["eff_same_ai_attempts"]
                skip_wait_min_min = dom_b["skip_wait_min_min"]
                skip_wait_max_min = dom_b["skip_wait_max_min"]
                record_db_on_skip = dom_b["record_db_on_skip"]
                ai_output_ng_check_enabled = dom_b["ai_output_ng_check_enabled"]
                eff_ai_output_ng_words = dom_b["eff_ai_output_ng_words"]

                sg_rate_limit_stop = dom_b["sg_rate_limit_stop"]
                sg_cooldown_hours = dom_b["sg_cooldown_hours"]
                sg_organic_browsing = dom_b["sg_organic_browsing"]
                sg_duplicate_guard = dom_b["sg_duplicate_guard"]
                auto_delete_cfg = dom_b["auto_delete"] if domain_key else account_auto_delete_cfg
                try:
                    browser_ctrl.organic_browsing_enabled = sg_organic_browsing
                except Exception:
                    pass
                if ai_engine != prev_ai_eng or ai_model != prev_ai_mod:
                    session_ai_override["engine"] = ai_engine
                    session_ai_override["model"] = ai_model
                if (uses_ai_flag or tf_mode != "off") and ai_engine and str(ai_engine).strip().lower() not in ["none", "off", "無効"]:
                    try:
                        from ai_generator import AIGenerator, AIDedicatedWindowManager
                        if AIGenerator.should_launch_ai_window(session_ai_override["engine"], ai_api_key, ai_dedicated_window):
                            AIDedicatedWindowManager.get_or_create_ai_page(
                                browser_ctrl.playwright,
                                headless=eff_headless_mode,
                                base_dir=base_dir,
                                initial_engine=session_ai_override["engine"],
                                has_api_key=AIGenerator.has_api_key(session_ai_override["engine"], ai_api_key),
                                slot_id=active_slot,
                                connection_url=ai_api_key
                            )
                    except Exception:
                        pass

            def _is_daily_limit_reached(act_key_chk: str, use_ai_chk: bool) -> tuple[bool, str]:
                db_act_chk = db_action_map.get(act_key_chk, act_key_chk.upper())
                src_chk = "ai" if use_ai_chk else "fixed"
                lim_chk = cur_ai_daily_max if use_ai_chk else cur_fixed_daily_max
                if lim_chk <= 0:
                    return False, ""
                today_cnt = db_mgr.get_today_sent_count(clean_account_id, db_act_chk, source_type=src_chk)
                if today_cnt >= lim_chk:
                    mode_lbl = "AI投稿" if use_ai_chk else "固定投稿"
                    return True, f"本日の{mode_lbl}最大投稿数上限 ({today_cnt}/{lim_chk}件) に到達済みのためスキップします"
                return False, ""

            # --- 各アクションを「アクションごとに設定されたモード」で順番実行 ---
            for act_key, act_title, a_cfg in active_action_jobs:
                if resume_act_key and act_key != resume_act_key:
                    continue
                use_ai = bool(a_cfg.get("ai_gen", False)) or act_key.endswith("_ai")
                do_like = bool(a_cfg.get("like_enabled", False))
                do_follow = bool(a_cfg.get("follow_enabled", False))
                apply_domain_runtime_settings(_action_domain_for_key(act_key), uses_ai_flag=use_ai)

                cap_hit, cap_reason = _is_daily_limit_reached(act_key, use_ai)
                if cap_hit:
                    log(f"🛑 [{act_title}] {cap_reason}")
                    continue

                act_modes = parse_mode_list(a_cfg.get("mode") or target_mode or "検索")
                act_min_int = float(a_cfg.get("min_interval", 300.0))
                act_max_int = float(a_cfg.get("max_interval", 900.0))
                if act_min_int > act_max_int:
                    act_min_int, act_max_int = act_max_int, act_min_int
                act_min_b = max(1, int(a_cfg.get("min_batch", 1)))
                act_max_b = max(act_min_b, int(a_cfg.get("max_batch", act_min_b)))

                start_mode_1idx = 1
                if resume_act_key and act_key == resume_act_key:
                    if 0 <= resume_mode_0idx < len(act_modes):
                        start_mode_1idx = resume_mode_0idx + 1
                    resume_act_key = ""
                    resume_mode_0idx = 0

                log("")
                log(f"{'='*58}")
                log(f"⚡ 【アクション実行開始: {act_title}】" + (f" (前回続きモード{start_mode_1idx}から再開)" if start_mode_1idx > 1 else ""))
                log(f"   設定モード ({len(act_modes)}個): {', '.join([lbl for _, lbl in act_modes])}")
                log(f"   連続処理目標: 最小{act_min_b}〜最大{act_max_b}件 / 1件ごと待機(ランダムインターバル): {target_min_sec:.0f}〜{target_max_sec:.0f}秒 / 連続処理後・実行間隔: {act_min_int:.0f}〜{act_max_int:.0f}秒 / AI生成: {'ON' if use_ai else 'OFF'} / いいね: {'ON' if do_like else 'OFF'} / フォロー: {'ON' if do_follow else 'OFF'}")
                log(f"   1日最大投稿数: 固定={'無制限' if cur_fixed_daily_max <= 0 else str(cur_fixed_daily_max) + '件'} / AI={'無制限' if cur_ai_daily_max <= 0 else str(cur_ai_daily_max) + '件'}" + (f" | メモ: {cur_action_memo}" if cur_action_memo else ""))
                log(f"{'='*58}")

                for mode_idx, (m_type, m_label) in enumerate(act_modes, start=1):
                    if mode_idx < start_mode_1idx:
                        continue
                    cap_hit_m, cap_reason_m = _is_daily_limit_reached(act_key, use_ai)
                    if cap_hit_m:
                        log(f"🛑 [{act_title} / {m_label}] {cap_reason_m}")
                        break
                    cur_cursor = (act_key, mode_idx - 1)
                    account_resume_state[clean_account_id] = cur_cursor
                    persist_recovery_checkpoint(base_dir, cycle_count, account_ready_times, active_account_id=clean_account_id)

                    saved_prog_fp = str(saved_prog.get("excel_fingerprint") or "") if isinstance(saved_prog, dict) else ""
                    saved_prog_mtype = str(saved_prog.get("m_type") or "") if isinstance(saved_prog, dict) else ""
                    resuming_this_mode = (
                        isinstance(saved_prog, dict)
                        and saved_prog.get("act_key") == act_key
                        and int(saved_prog.get("mode_0idx", -1)) == (mode_idx - 1)
                        and (not saved_prog_mtype or saved_prog_mtype == m_type)
                        and (not acc_excel_fp or (bool(saved_prog_fp) and saved_prog_fp == acc_excel_fp))
                    )
                    restored_rem_targets = []
                    if resuming_this_mode and isinstance(saved_prog.get("remaining_targets"), list) and saved_prog.get("remaining_targets"):
                        chk_db_act = db_action_map.get(act_key, "DM")
                        for rt in saved_prog.get("remaining_targets") or []:
                            if not isinstance(rt, dict):
                                continue
                            rt_u = normalize_screen_name(rt.get("アカウント名") or rt.get("ターゲットURL") or "")
                            rt_tu = normalize_tweet_url(rt.get("ツイートURL") or rt.get("ターゲットURL") or "")
                            if not rt_u or is_placeholder_target(rt_u) or db_mgr.is_user_unavailable(rt_u):
                                continue
                            if (chk_db_act, rt_u.lower()) in session_skipped_targets:
                                continue
                            if db_mgr.is_registered_in_db(rt_u, action_type=chk_db_act, target_url=rt_tu):
                                continue
                            restored_rem_targets.append(rt)

                    if resuming_this_mode and restored_rem_targets:
                        batch_target_count = max(act_min_b, min(act_max_b, int(saved_prog.get("batch_target_count") or random.randint(act_min_b, act_max_b))))
                        mode_success_count = int(saved_prog.get("mode_success_count") or 0)
                        did_send_action = bool(saved_prog.get("did_send_action", False))
                    else:
                        batch_target_count = random.randint(act_min_b, act_max_b)
                        mode_success_count = 0
                        did_send_action = False
                    if resuming_this_mode:
                        saved_prog = {}

                    # 前のモード・アクションから持ち越された待機があれば、次モードの収集前に消化または1窓譲歩する
                    if batch_cooldown_pending is not None:
                        cd_title, cd_min, cd_max, cd_done, cd_goal = batch_cooldown_pending
                        batch_cooldown_pending = None
                        target_wait_pending = False
                        skip_wait_pending = None
                        _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, restored_rem_targets, m_type_val=m_type)
                        batch_wait = random.uniform(float(cd_min), float(cd_max))
                        log(f"⏸️ [{cd_title}] 連続処理 {cd_done}件完了のため、次の処理前に実行間隔 {batch_wait:.1f} 秒待機します（実行間隔 {float(cd_min):.0f}秒〜{float(cd_max):.0f}秒）...")
                        wait_between_targets(batch_wait, str(cd_title), int(cd_done), int(cd_goal), float(cd_min), float(cd_max), wait_kind="連続処理後・実行間隔", yield_cursor=cur_cursor)
                    elif skip_wait_pending is not None:
                        sw_code, sw_title, sw_done, sw_goal = skip_wait_pending
                        skip_wait_pending = None
                        target_wait_pending = False
                        _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, restored_rem_targets, m_type_val=m_type)
                        wait_after_skip_if_configured(str(sw_code), str(sw_title), int(sw_done), int(sw_goal), yield_cursor=cur_cursor)
                    elif target_wait_pending:
                        target_wait_pending = False
                        _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, restored_rem_targets, m_type_val=m_type)
                        t_wait = random.uniform(target_min_sec, target_max_sec)
                        wait_between_targets(t_wait, act_title, mode_success_count, batch_target_count, target_min_sec, target_max_sec, wait_kind="ランダムインターバル", yield_cursor=cur_cursor)

                    check_pause_state(f"{act_title} モード [{mode_idx}/{len(act_modes)}: {m_label}] 開始前")
                    eff_fetch_limit = max(target_read_limit * 4, batch_target_count * 6, 40) if (tf_mode != "off" and m_type != "LIST" and target_read_limit > 0) else 0
                    if restored_rem_targets:
                        mode_targets = restored_rem_targets
                        log(f"📋 【途中ターゲット引継ぎ】@{clean_account_id} [{act_title} / {m_label}] 前回残ターゲット {len(mode_targets)}件 / 成功済み {mode_success_count}/{batch_target_count}件 から再開します！")
                    else:
                        mode_targets = collect_targets_for_mode(m_type, m_label, act_key=act_key, collect_limit_override=eff_fetch_limit)
                        if not mode_targets and m_type != "LIST":
                            log(f"🔄 [{act_title} / {m_label}] ターゲットを取得できなかったため、ページを再読み込みして再探索します...")
                            _rw_start = time.time()
                            while time.time() - _rw_start < 3.0:
                                check_app_termination(base_dir, browser_ctrl)
                                check_pause_state("ターゲット再探索待機中", browser_ctrl)
                                time.sleep(0.5)
                            try:
                                browser_ctrl.recover_if_stuck("", f"{m_label}ターゲット未取得のため再読み込み")
                            except Exception:
                                pass
                            mode_targets = collect_targets_for_mode(m_type, m_label, act_key=act_key, force_refresh=True, collect_limit_override=eff_fetch_limit)
                    if not mode_targets:
                        log(f"ℹ️ [{act_title} / {m_label}] 完全新規の有効ターゲットが0件でした。次のモードへ進みます。")
                        continue

                    log(f"📋 [{act_title} / {m_label}] 取得新規ターゲット: {len(mode_targets)}件 / 目標連続処理数: {batch_target_count}件 (現在成功: {mode_success_count}件)")
                    _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, mode_targets, m_type_val=m_type)

                    max_replenish_rounds = 2 if (tf_mode != "off" and m_type != "LIST") else 0
                    replenish_round = 0
                    last_target_was_skip = False
                    last_skip_res_code = ""

                    while True:
                        round_filter_skips = 0
                        for t_idx, target in enumerate(mode_targets, start=1):
                            if mode_success_count >= batch_target_count:
                                log(f"🎯 [{act_title} / {m_label}] 目標件数 ({batch_target_count}件) の処理を完了しました！")
                                break
                            cap_hit_t, cap_reason_t = _is_daily_limit_reached(act_key, use_ai)
                            if cap_hit_t:
                                log(f"🛑 [{act_title} / {m_label}] {cap_reason_t}")
                                break
                            is_ok, res_code = execute_single_action_on_target(
                                act_key,
                                target,
                                t_idx,
                                len(mode_targets),
                                current_success_count=mode_success_count,
                                target_batch_goal=batch_target_count,
                                use_ai=use_ai,
                                do_like=do_like,
                                do_follow=do_follow
                            )
                            acc_excel_fp = _sync_acc_excel_fingerprint() or acc_excel_fp
                            rem_after_t = mode_targets[t_idx:]
                            if res_code in ("SKIPPED_NG_WORD", "SKIPPED_AI_FILTER", "SKIPPED_AI_RULE", "AI_ERROR_SKIP", "ALREADY_IN_SHEET", "ALREADY_EXTRACTED", "SKIPPED_INBOX_CLOSED", "SUSPENDED"):
                                round_filter_skips += 1
                            if is_ok:
                                last_target_was_skip = False
                                last_skip_res_code = ""
                                skip_wait_pending = None
                                mode_success_count += 1
                                total_actions_performed += 1
                                if res_code != "EXTRACTED":
                                    did_send_action = True
                                    actions_since_detour += 1
                                    try:
                                        browser_ctrl.save_portable_session(clear_rebind_flag=True)
                                    except Exception:
                                        pass
                                    maybe_perform_organic_detour()
                                _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, rem_after_t, m_type_val=m_type)
                                if mode_success_count < batch_target_count and t_idx < len(mode_targets):
                                    if res_code == "EXTRACTED":
                                        time.sleep(random.uniform(1.2, 2.5))
                                    else:
                                        wait_time = random.uniform(target_min_sec, target_max_sec)
                                        wait_between_targets(wait_time, act_title, mode_success_count, batch_target_count, target_min_sec, target_max_sec, wait_kind="ランダムインターバル", yield_cursor=cur_cursor)
                            else:
                                last_target_was_skip = True
                                last_skip_res_code = res_code
                                has_more_in_round = (t_idx < len(mode_targets)) and (mode_success_count < batch_target_count)
                                will_replenish = (not has_more_in_round) and (mode_success_count < batch_target_count) and (replenish_round < max_replenish_rounds) and (round_filter_skips > 0)
                                if has_more_in_round or will_replenish:
                                    skip_wait_pending = None
                                    _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, rem_after_t, m_type_val=m_type)
                                    wait_after_skip_if_configured(res_code, act_title, mode_success_count, batch_target_count, yield_cursor=cur_cursor)
                                else:
                                    if res_code not in SKIP_PRECHECK_NO_WAIT_CODES:
                                        skip_wait_pending = (res_code, act_title, mode_success_count, batch_target_count)
                                    _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, rem_after_t, m_type_val=m_type)

                        if mode_success_count >= batch_target_count or replenish_round >= max_replenish_rounds or round_filter_skips == 0:
                            break
                        replenish_round += 1
                        shortfall = max(1, batch_target_count - mode_success_count)
                        rep_limit = max(shortfall * 6, 30)
                        log(f"🔄 [除外補充 {replenish_round}/{max_replenish_rounds}] フィルタ除外が発生し目標未達 ({mode_success_count}/{batch_target_count}件) のため、新規候補を自動補充探索します...")
                        next_targets = collect_targets_for_mode(m_type, m_label, act_key=act_key, force_refresh=True, collect_limit_override=rep_limit)
                        if not next_targets:
                            log(f"   ℹ️ [除外補充] 追加の新規候補が見つからなかったため、このモードを完了します。")
                            if last_target_was_skip and last_skip_res_code and last_skip_res_code not in SKIP_PRECHECK_NO_WAIT_CODES:
                                skip_wait_pending = (last_skip_res_code, act_title, mode_success_count, batch_target_count)
                            break
                        mode_targets = next_targets
                        _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, mode_success_count, did_send_action, mode_targets, m_type_val=m_type)

                    if did_send_action:
                        if mode_success_count >= batch_target_count:
                            batch_cooldown_pending = (act_title, act_min_int, act_max_int, mode_success_count, batch_target_count)
                            target_wait_pending = False
                            skip_wait_pending = None
                        elif mode_success_count > 0 and not last_target_was_skip:
                            target_wait_pending = True
                        else:
                            target_wait_pending = False

                    _persist_mode_progress_snapshot(act_key, mode_idx - 1, batch_target_count, 0, False, [], m_type_val=m_type)
                    log(f"✅ [{act_title} / {m_label}] 完了 (成功: {mode_success_count}件 / 目標: {batch_target_count}件)")

            # --- 全アクション終了後のフォールバック＆新規アカウント救済 ---
            if total_actions_performed == 0 and active_action_jobs:
                fb_first_key = active_action_jobs[0][0]
                fb_first_use_ai = bool(active_action_jobs[0][2].get("ai_gen", False)) or fb_first_key.endswith("_ai")
                apply_domain_runtime_settings(_action_domain_for_key(fb_first_key), uses_ai_flag=fb_first_use_ai)
                configured_mode_types = {
                    mt
                    for (_, _, acfg) in active_action_jobs
                    for (mt, _) in parse_mode_list(acfg.get("mode") or target_mode or "検索")
                }
                any_tf_active = any(
                    _resolve_domain_bundle(_action_domain_for_key(ak))["tf_mode"] != "off"
                    for ak, _, _ in active_action_jobs
                )
                if any_tf_active or tf_mode != "off":
                    log("")
                    log("ℹ️ 【ターゲット選別完了】ターゲット選別モードONで新規合格者が0件だったため、無関係アカウントへの誤爆防止のため自動救済探索は行わず安全終了します。")
                elif configured_mode_types and configured_mode_types.issubset({"URL_REPLY", "URL_FOLLOW"}):
                    log("")
                    log("ℹ️ 【URLリスト専用終了】URLリスト系モードのみが指定されており、新規ターゲットが見つからなかったため（相互フォロー検索等の自動救済は行わず）このまま安全終了します。")
                else:
                    log("")
                    log("⚠️ 【全モード完了確認】設定されたモードによる実行件数が0件でした。Excel内の未送信・DB未登録ターゲットまたは自動救済を確認します...")
                    act_key_fb = active_action_jobs[0][0]
                    fb_db_act = db_action_map.get(act_key_fb, "DM")
                    fb_skip_fn = lambda u, tu="": (not u) or is_placeholder_target(u) or db_mgr.is_user_unavailable(u) or ((fb_db_act, u.lower()) in session_skipped_targets) or db_mgr.is_registered_in_db(u, action_type=fb_db_act, target_url=tu)
                    raw_existing = config_mgr.load_targets(limit=0, target_path_override=acc_target_path)
                    existing_targets = [
                        it for it in raw_existing
                        if not fb_skip_fn(normalize_screen_name(it.get("アカウント名") or it.get("ターゲットURL") or ""), normalize_tweet_url(it.get("ツイートURL") or it.get("ターゲットURL") or ""))
                    ]
                    if target_read_limit > 0:
                        existing_targets = existing_targets[:target_read_limit]
                    allow_mutual_rescue = bool(configured_mode_types & {"SEARCH", "SEARCH_LATEST", "SEARCH_TOP", "LIST", "MUTUAL"})
                    if not existing_targets and allow_mutual_rescue:
                        log("💡 【新規アカウント救済モード】標準キーワード「相互フォロー (最新)」からDB未登録のアクティブユーザーを探索します...")
                        auto_found = browser_ctrl.collect_targets_from_search("相互フォロー", search_type="最新", scroll_limit=scroll_limit, max_targets=target_read_limit, should_skip_fn=fb_skip_fn)
                        append_collected_items(auto_found, "自動救済:相互フォロー(最新)", existing_targets)

                    if existing_targets:
                        act_key, act_title, a_cfg = active_action_jobs[0]
                        act_min_int = float(a_cfg.get("min_interval", 300.0))
                        act_max_int = float(a_cfg.get("max_interval", 900.0))
                        act_min_b = max(1, int(a_cfg.get("min_batch", 1)))
                        act_max_b = max(act_min_b, int(a_cfg.get("max_batch", act_min_b)))
                        batch_target_count = random.randint(act_min_b, act_max_b)
                        use_ai = bool(a_cfg.get("ai_gen", False)) or act_key.endswith("_ai")
                        do_like = bool(a_cfg.get("like_enabled", False))
                        do_follow = bool(a_cfg.get("follow_enabled", False))
                        fb_success_count = 0
                        for t_idx, target in enumerate(existing_targets, start=1):
                            if fb_success_count >= batch_target_count:
                                break
                            cap_hit_fb, cap_reason_fb = _is_daily_limit_reached(act_key, use_ai)
                            if cap_hit_fb:
                                log(f"🛑 [{act_title}] {cap_reason_fb}")
                                break
                            is_ok, fb_res_code = execute_single_action_on_target(act_key, target, t_idx, len(existing_targets), fb_success_count, batch_target_count, use_ai=use_ai, do_like=do_like, do_follow=do_follow)
                            if is_ok:
                                fb_success_count += 1
                                total_actions_performed += 1
                                actions_since_detour += 1
                                maybe_perform_organic_detour()
                                if fb_success_count < batch_target_count and t_idx < len(existing_targets):
                                    wait_between_targets(random.uniform(target_min_sec, target_max_sec), act_title, fb_success_count, batch_target_count, target_min_sec, target_max_sec, wait_kind="ランダムインターバル")
                            elif fb_success_count < batch_target_count and t_idx < len(existing_targets):
                                wait_after_skip_if_configured(fb_res_code, act_title, fb_success_count, batch_target_count)
                    else:
                        log("ℹ️ 有効なターゲットが見つかりませんでした（サンプル/ダミーターゲットは除外）。再読み込み後も取得できなかったため安全に終了します。")

            # --- 受信DM / 受信リプライ 個別自動返信実行 (通常アクションとは独立設定) ---
            def _sleep_incoming_interval(wait_s: float, stage_lbl: str):
                end_t = time.time() + max(0.0, float(wait_s))
                while time.time() < end_t:
                    check_app_termination(base_dir, browser_ctrl)
                    check_pause_state(stage_lbl, browser_ctrl)
                    time.sleep(min(0.5, max(0.05, end_t - time.time())))

            def _generate_incoming_reply_body(
                inc_kind: str,
                inc_cfg: dict,
                partner_screen_name: str,
                partner_disp: str,
                incoming_text: str,
                thread_ctx: str = "",
                tweet_url: str = "",
            ) -> tuple[str, str, str]:
                """受信DM / 受信リプ返信文を生成。戻り値: (text, gen_mode 'AI'|'固定', ai_label)"""
                use_inc_ai = bool(inc_cfg.get("ai_gen", False))
                dom_b = _resolve_domain_bundle("dm" if inc_kind == "dm" else "reply")
                eng = dom_b.get("ai_engine") or ai_engine
                key = dom_b.get("ai_api_key") or ai_api_key
                mod = dom_b.get("ai_model") or ai_model
                fb_spec = dom_b.get("ai_fallback_models") or ai_fallback_models
                use_win = bool(dom_b.get("ai_dedicated_window", ai_dedicated_window))
                same_att = int(dom_b.get("eff_same_ai_attempts", eff_same_ai_attempts) or 3)
                ng_words = list(dom_b.get("eff_ai_output_ng_words") or eff_ai_output_ng_words or [])

                ft_mode = str(inc_cfg.get("fixed_text_mode") or "sequential").strip().lower()
                ft_list = [str(x).strip() for x in (inc_cfg.get("fixed_texts") or []) if str(x or "").strip()]
                base_prompt_cfg = dict(acc_dm_prompt_cfg if inc_kind == "dm" else acc_reply_prompt_cfg)
                if str(inc_cfg.get("ai_role") or "").strip():
                    base_prompt_cfg["role"] = str(inc_cfg.get("ai_role")).strip()
                if str(inc_cfg.get("ai_instruction") or "").strip():
                    base_prompt_cfg["instruction"] = str(inc_cfg.get("ai_instruction")).strip()
                if str(inc_cfg.get("ai_output_rule") or "").strip():
                    base_prompt_cfg["output_rule"] = str(inc_cfg.get("ai_output_rule")).strip()

                log_act_key = "incoming_dm" if inc_kind == "dm" else "incoming_reply"
                db_act_key = "DM" if inc_kind == "dm" else "REPLY"
                recent_list: list[str] = []
                seen_r: set[str] = set()
                try:
                    for tx in (db_mgr.get_recent_sent_messages(clean_account_id, db_act_key, limit=15) or []):
                        s_tx = str(tx or "").strip()
                        if s_tx and s_tx not in seen_r:
                            seen_r.add(s_tx)
                            recent_list.append(s_tx)
                except Exception:
                    pass
                try:
                    for tx in (config_mgr.load_recent_sent_texts_from_excel(target_path_override=acc_target_path, action_type=log_act_key, limit=15) or []):
                        s_tx = str(tx or "").strip()
                        if s_tx and s_tx not in seen_r:
                            seen_r.add(s_tx)
                            recent_list.append(s_tx)
                except Exception:
                    pass
                recent_list = recent_list[:18]

                if use_inc_ai and eng and str(eng).strip().lower() not in ("none", "off", "無効"):
                    try:
                        from ai_generator import AIGenerator
                        custom_instr = str(base_prompt_cfg.get("instruction") or "").strip()
                        ok_i, ai_txt, used_lbl = AIGenerator.generate_comment_with_fallback(
                            engine=eng,
                            post_url=tweet_url,
                            post_text=thread_ctx or incoming_text,
                            action_type=inc_kind,
                            target_name=partner_disp or partner_screen_name,
                            api_key=key,
                            custom_prompt=custom_instr,
                            playwright=browser_ctrl.playwright,
                            page=browser_ctrl.page,
                            use_dedicated_window=use_win,
                            base_dir=base_dir,
                            slot_id=active_slot,
                            headless=eff_headless_mode,
                            prompt_config=base_prompt_cfg,
                            model_name=mod,
                            fallback_spec=fb_spec,
                            logger=log,
                            author_id=partner_screen_name,
                            my_account_id=clean_account_id,
                            max_same_ai_attempts=same_att,
                            output_ng_words=ng_words,
                            recent_sent_messages=recent_list,
                        )
                        if not eff_headless_mode:
                            try:
                                browser_ctrl.activate_window(force=True)
                            except Exception:
                                pass
                        cand_s = str(ai_txt or "").strip()
                        if ok_i and cand_s:
                            if AIGenerator.is_skip_token_prefix(cand_s) or AIGenerator.detect_skip_response(cand_s)[0] or AIGenerator.detect_ai_refusal_response(cand_s)[0]:
                                return f"{AIGenerator.SKIP_SIGNAL_PREFIX}受信自動返信AIスキップ", "AI", str(used_lbl or "")
                            if ng_words and AIGenerator.detect_ai_output_ng_word(cand_s, ng_words=ng_words)[0]:
                                return f"{AIGenerator.SKIP_SIGNAL_PREFIX}AI出力NG語句検知", "AI", str(used_lbl or "")
                            if not AIGenerator.is_prompt_echo(cand_s, "") and not AIGenerator.is_loading_placeholder(cand_s):
                                if ft_mode in ("sequential", "random") and ft_list:
                                    if ft_mode == "random":
                                        ft_chosen = random.choice(ft_list)
                                    else:
                                        ft_chosen = pick_next_template(f"inc_ai_fixed_{inc_kind}", ft_list, ft_list[0])
                                    ft_chosen = format_template_message(ft_chosen, partner_disp or partner_screen_name, partner_screen_name, preserve_unresolved=False).strip()
                                    if ft_chosen:
                                        cand_s = f"{cand_s.rstrip()}\n\n{ft_chosen}"
                                return cand_s, "AI", str(used_lbl or "")
                    except Exception as inc_ai_err:
                        log(f"   ⚠️ [受信{inc_kind.upper()}AI生成通知] {inc_ai_err} → 固定文章へフォールバック")

                default_inc = (
                    "{name}さん、ご連絡ありがとうございます！メッセージ拝見しました。"
                    if inc_kind == "dm"
                    else "リプライありがとうございます！コメントとても嬉しいです✨"
                )
                cands_f = ft_list or [default_inc]
                if ft_mode == "random" and len(cands_f) > 1:
                    chosen_f = random.choice(cands_f)
                else:
                    chosen_f = pick_next_template(f"inc_fixed_{inc_kind}", cands_f, default_inc)
                final_f = format_template_message(chosen_f, partner_disp or partner_screen_name, partner_screen_name, preserve_unresolved=False).strip()
                return final_f, "固定", ""

            def run_incoming_dm_auto_reply(inc_cfg: dict):
                if not inc_cfg.get("enabled"):
                    return
                use_ai_dm = bool(inc_cfg.get("ai_gen", False))
                src_type = "ai" if use_ai_dm else "fixed"
                d_lim = int(inc_cfg.get("ai_daily_max" if use_ai_dm else "fixed_daily_max", 0) or 0)
                if d_lim > 0:
                    cur_d_cnt = db_mgr.get_today_incoming_reply_count("dm", source_type=src_type)
                    if cur_d_cnt >= d_lim:
                        log(f"🛑 [受信DM自動返信] 本日の上限 ({cur_d_cnt}/{d_lim}件) に到達済みのためスキップします")
                        return

                max_run = max(1, int(inc_cfg.get("max_per_run", 3) or 3))
                min_int = float(inc_cfg.get("min_interval", 30.0) or 30.0)
                max_int = float(inc_cfg.get("max_interval", 90.0) or 90.0)
                if min_int > max_int:
                    min_int, max_int = max_int, min_int
                inc_memo = str(inc_cfg.get("memo") or "").strip()
                eff_pass = dm_passcode or browser_ctrl.current_passcode

                log("")
                log("📥 【受信DM自動返信】受信トレイの未返信メッセージを確認します...")
                candidates = browser_ctrl.collect_incoming_dms(
                    own_account_id=clean_account_id,
                    max_convos=max(3, max_run * 2),
                    passcode=eff_pass,
                    stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                )
                replied_cnt = 0
                for cand in candidates:
                    if replied_cnt >= max_run:
                        break
                    if d_lim > 0 and db_mgr.get_today_incoming_reply_count("dm", source_type=src_type) >= d_lim:
                        log(f"🛑 [受信DM自動返信] 実行中に本日の上限 ({d_lim}件) に到達したため停止します")
                        break
                    convo_key = str(cand.get("convo_key") or "").strip()
                    convo_url = str(cand.get("convo_url") or "").strip()
                    p_handle = str(cand.get("screen_name") or "").strip()
                    p_disp = str(cand.get("display_name") or "").strip()
                    last_in = str(cand.get("last_incoming_text") or "").strip()
                    t_ctx = str(cand.get("thread_context") or last_in).strip()
                    if not convo_key or not convo_url or db_mgr.has_replied_incoming_dm(convo_key):
                        continue
                    if p_handle and db_mgr.is_user_unavailable(p_handle):
                        continue

                    reply_body, r_gen_mode, r_ai_lbl = _generate_incoming_reply_body(
                        "dm", inc_cfg, p_handle, p_disp, last_in, thread_ctx=t_ctx, tweet_url=convo_url
                    )
                    if not reply_body or reply_body.startswith("__AI_SKIP_RULE__:"):
                        log(f"   ⏭️ [受信DM返信スキップ] @{p_handle or '相手'}: AI出力スキップルールに該当")
                        continue

                    log(f"   ✉️ [受信DM自動返信 {replied_cnt + 1}/{max_run}] @{p_handle or '相手'}: 「{reply_body[:35]}...」")
                    st, det = browser_ctrl.send_dm_in_conversation(
                        convo_url=convo_url,
                        message_text=reply_body,
                        passcode=eff_pass,
                        target_display_name=p_disp or p_handle,
                        partner_screen_name=p_handle,
                        incoming_text=last_in,
                    )
                    log(f"   ✉️ [受信DM返信結果] {st} ({det})")
                    r_src = "ai" if r_gen_mode == "AI" else "fixed"
                    if st == "SUCCESS":
                        db_mgr.record_incoming_dm_reply(
                            convo_key=convo_key,
                            partner_screen_name=p_handle,
                            convo_url=convo_url,
                            incoming_text=last_in,
                            reply_text=reply_body,
                            source_type=r_src,
                            status="SUCCESS",
                        )
                        try:
                            db_mgr.record_sent_message_text(clean_account_id, "DM", reply_body)
                        except Exception:
                            pass
                        try:
                            config_mgr.append_sent_log(
                                target_path_override=acc_target_path,
                                action_type="受信DM返信",
                                target_id=p_handle,
                                target_url=convo_url,
                                sent_text=reply_body,
                                gen_mode="AI生成" if r_src == "ai" else "固定文章",
                                ai_label=r_ai_lbl,
                                result="SUCCESS",
                                memo=inc_memo,
                            )
                        except Exception:
                            pass
                        replied_cnt += 1
                    elif st in ("INBOX_CLOSED", "DM_REJECTED"):
                        db_mgr.record_incoming_dm_reply(
                            convo_key=convo_key,
                            partner_screen_name=p_handle,
                            convo_url=convo_url,
                            incoming_text=last_in,
                            reply_text=det,
                            source_type=r_src,
                            status=st,
                        )
                    trigger_rate_limit_abort_if_needed(st, det, "受信DM返信")
                    if st == "SUCCESS" and replied_cnt < max_run:
                        w_sec = random.uniform(min_int, max_int)
                        if w_sec > 0.5:
                            log(f"   ☕ [受信DM返信待機] 次の確認/返信まで {w_sec:.1f}秒待機中...")
                            _sleep_incoming_interval(w_sec, "受信DM自動返信待機")

            def run_incoming_mention_auto_reply(inc_cfg: dict):
                if not inc_cfg.get("enabled"):
                    return
                if shadowban_dm_only_mode:
                    log("🛡️ [受信リプ自動返信停止] シャドウバン放置期間中のため、受信リプライへの返信を自動スキップします。")
                    return
                use_ai_rp = bool(inc_cfg.get("ai_gen", False))
                src_type = "ai" if use_ai_rp else "fixed"
                d_lim = int(inc_cfg.get("ai_daily_max" if use_ai_rp else "fixed_daily_max", 0) or 0)
                if d_lim > 0:
                    cur_d_cnt = db_mgr.get_today_incoming_reply_count("reply", source_type=src_type)
                    if cur_d_cnt >= d_lim:
                        log(f"🛑 [受信リプ自動返信] 本日の上限 ({cur_d_cnt}/{d_lim}件) に到達済みのためスキップします")
                        return

                max_run = max(1, int(inc_cfg.get("max_per_run", 3) or 3))
                min_int = float(inc_cfg.get("min_interval", 40.0) or 40.0)
                max_int = float(inc_cfg.get("max_interval", 120.0) or 120.0)
                if min_int > max_int:
                    min_int, max_int = max_int, min_int
                inc_memo = str(inc_cfg.get("memo") or "").strip()
                inc_do_like = bool(inc_cfg.get("like_enabled", False))
                inc_do_follow = bool(inc_cfg.get("follow_enabled", False))

                log("")
                log("📥 【受信リプ自動返信】通知のメンション/リプライを確認します...")
                mentions = browser_ctrl.collect_incoming_replies(
                    own_account_id=clean_account_id,
                    max_items=max(3, max_run * 2),
                    stop_checker=lambda: check_app_termination(base_dir, browser_ctrl),
                )
                replied_cnt = 0
                for m_item in mentions:
                    if replied_cnt >= max_run:
                        break
                    if d_lim > 0 and db_mgr.get_today_incoming_reply_count("reply", source_type=src_type) >= d_lim:
                        log(f"🛑 [受信リプ自動返信] 実行中に本日の上限 ({d_lim}件) に到達したため停止します")
                        break
                    t_url = normalize_tweet_url(m_item.get("tweet_url") or "") or str(m_item.get("tweet_url") or "").strip()
                    t_id = str(m_item.get("tweet_id") or "").strip()
                    t_user = normalize_screen_name(m_item.get("screen_name") or "")
                    t_disp = str(m_item.get("display_name") or "").strip()
                    t_text = str(m_item.get("tweet_text") or "").strip()
                    if not t_url or not t_user or db_mgr.has_replied_incoming_mention(target_url=t_url, tweet_id=t_id):
                        continue
                    if db_mgr.is_user_unavailable(t_user):
                        continue

                    reply_body, r_gen_mode, r_ai_lbl = _generate_incoming_reply_body(
                        "reply", inc_cfg, t_user, t_disp, t_text, thread_ctx=t_text, tweet_url=t_url
                    )
                    if not reply_body or reply_body.startswith("__AI_SKIP_RULE__:"):
                        log(f"   ⏭️ [受信リプ返信スキップ] @{t_user}: AI出力スキップルールに該当")
                        continue

                    log(f"   💬 [受信リプ自動返信 {replied_cnt + 1}/{max_run}] @{t_user} ({t_url}): 「{reply_body[:35]}...」")
                    browser_ctrl.activate_window(force=True)
                    st, det = browser_ctrl.send_reply(t_user, reply_body, tweet_url=t_url)
                    log(f"   💬 [受信リプ返信結果] {st} ({det})")
                    r_src = "ai" if r_gen_mode == "AI" else "fixed"
                    if st == "SUCCESS":
                        db_mgr.record_incoming_mention_reply(
                            target_url=t_url,
                            tweet_id=t_id,
                            target_screen_name=t_user,
                            incoming_text=t_text,
                            reply_text=reply_body,
                            source_type=r_src,
                            status="SUCCESS",
                        )
                        try:
                            db_mgr.record_sent_message_text(clean_account_id, "REPLY", reply_body)
                        except Exception:
                            pass
                        try:
                            config_mgr.append_sent_log(
                                target_path_override=acc_target_path,
                                action_type="受信リプ返信",
                                target_id=t_user,
                                target_url=t_url,
                                sent_text=reply_body,
                                gen_mode="AI生成" if r_src == "ai" else "固定文章",
                                ai_label=r_ai_lbl,
                                result="SUCCESS",
                                memo=inc_memo,
                            )
                        except Exception:
                            pass
                        if inc_do_like:
                            try:
                                t_url_key = (normalize_tweet_url(t_url) or t_url or "").strip().lower()
                                if t_url_key in session_liked_urls:
                                    log(f"   ⏩ [受信リプ連動いいね] 対象ポスト ({t_url}) は本セッション内でいいね済みのためスキップ")
                                elif db_mgr.is_already_sent(t_user, action_type="LIKE", target_url=t_url):
                                    if t_url_key:
                                        session_liked_urls.add(t_url_key)
                                    log(f"   ⏩ [受信リプ連動いいね] 対象ポスト ({t_url}) は過去にいいね済みのためスキップ")
                                else:
                                    l_st, l_det = browser_ctrl.like_recent_post(t_user, tweet_url=t_url)
                                    if l_st in ("SUCCESS", "ALREADY_LIKED") and t_url_key:
                                        session_liked_urls.add(t_url_key)
                                    db_mgr.record_sent(t_user, account_id, "LIKE", l_st, l_det, target_url=t_url)
                                    if l_st == "SUCCESS":
                                        enqueue_delete_if_applicable("LIKE", t_user, target_url=t_url)
                                    trigger_rate_limit_abort_if_needed(l_st, l_det, "受信リプ連動いいね")
                            except RateLimitCooldownAbort:
                                raise
                            except Exception:
                                pass
                        if inc_do_follow:
                            try:
                                inc_u_key = t_user.lower()
                                if inc_u_key in session_followed_users:
                                    log(f"   ⏩ [受信リプ連動フォロー] @{t_user} は本セッション内でフォロー済みのためスキップ")
                                elif db_mgr.is_already_sent(t_user, action_type="FOLLOW"):
                                    session_followed_users.add(inc_u_key)
                                    log(f"   ⏩ [受信リプ連動フォロー] @{t_user} は過去にフォロー済みのためスキップ")
                                else:
                                    f_st, f_det = browser_ctrl.follow_user(t_user)
                                    if f_st in ("SUCCESS", "ALREADY_FOLLOWING"):
                                        session_followed_users.add(inc_u_key)
                                    db_mgr.record_sent(t_user, account_id, "FOLLOW", f_st, f_det)
                                    if f_st == "SUCCESS":
                                        enqueue_delete_if_applicable("FOLLOW", t_user)
                                    trigger_rate_limit_abort_if_needed(f_st, f_det, "受信リプ連動フォロー")
                            except RateLimitCooldownAbort:
                                raise
                            except Exception:
                                pass
                        replied_cnt += 1
                    trigger_rate_limit_abort_if_needed(st, det, "受信リプ返信")
                    if st == "SUCCESS" and replied_cnt < max_run:
                        w_sec = random.uniform(min_int, max_int)
                        if w_sec > 0.5:
                            log(f"   ☕ [受信リプ返信待機] 次の確認/返信まで {w_sec:.1f}秒待機中...")
                            _sleep_incoming_interval(w_sec, "受信リプ自動返信待機")

            if not session_failed:
                if dm_incoming_cfg.get("enabled"):
                    run_incoming_dm_auto_reply(dm_incoming_cfg)
                if reply_incoming_cfg.get("enabled") and not shadowban_dm_only_mode:
                    run_incoming_mention_auto_reply(reply_incoming_cfg)
                try:
                    browser_ctrl.save_portable_session(clear_rebind_flag=True)
                except Exception:
                    pass
                try:
                    process_due_auto_deletes("セッション終了前")
                except Exception:
                    pass
                health_mgr.record_success(clean_account_id)

        except RateLimitCooldownAbort:
            session_failed = True
        except OneWindowYieldToOtherAccount as yld_err:
            yielded_for_other_account = True
            yield_override_wait_sec = yld_err.wait_sec
            account_pending_waits.pop(clean_account_id, None)
            if yld_err.resume_act_key:
                account_resume_state[clean_account_id] = (yld_err.resume_act_key, yld_err.resume_mode_idx)
        except Exception as e:
            session_failed = True
            log(f"⚠️ アカウント [{account_id}] の処理中に予期せぬエラーが発生しました: {e}。このアカウントを安全にスキップし、次のアカウントへ進みます。")
            try:
                if browser_ctrl:
                    browser_ctrl.capture_error_screenshot("account_exception", clean_account_id)
            except Exception:
                pass
            try:
                res_h = health_mgr.record_failure(clean_account_id, reason=str(e), pause_hours=1.0, immediate_pause=False, threshold=3)
                if res_h.get("newly_paused"):
                    log(f"⛔ 【自動休止(サーキットブレーカー)】アカウント [{account_id}] が連続エラー ({res_h.get('consecutive_failures')}回) のため一時休止されました。")
            except Exception:
                pass
            traceback.print_exc()
        finally:
            check_pause_state("ブラウザ終了前")
            try:
                from ai_generator import AIDedicatedWindowManager
                AIDedicatedWindowManager.close_ai_window()
            except Exception:
                pass
            if browser_ctrl:
                try:
                    browser_ctrl.close()
                except Exception:
                    pass
            if acquired_semaphore and slot_semaphore is not None:
                try:
                    slot_semaphore.release()
                except Exception:
                    pass
            log(f"🏁 アカウント [{account_id}] のブラウザを完全に閉じました (ログ: {acc_logger.log_path})")
            log(f"   ✨ メモリ完全開放完了（スロット{active_slot}解放 / 低スペックPC対応）")
            set_current_logger(None)

            if not yielded_for_other_account and not delete_only_mode:
                account_resume_state.pop(clean_account_id, None)
                account_mode_progress.pop(clean_account_id, None)
                account_pending_waits.pop(clean_account_id, None)

            # 通常実行完了時のみ次回周回待機時刻を更新（自動削除専用起動では本来の通常周回時刻を維持）
            if yielded_for_other_account and yield_override_wait_sec > 0.0:
                account_ready_times[clean_account_id] = time.time() + yield_override_wait_sec
                log(f"⏰ アカウント [{account_id}] の続き実行予定: 約{yield_override_wait_sec:.1f}秒後（他アカウントへ1窓を譲歩済み）")
            elif not delete_only_mode:
                next_interval = random.uniform(account_min_sec, account_max_sec)
                account_ready_times[clean_account_id] = time.time() + next_interval
                log(f"⏰ 次回のアカウント [{account_id}] 実行可能時間: 約{next_interval:.1f}秒後 (実行間隔設定: {account_min_sec:.0f}秒 〜 {account_max_sec:.0f}秒)")
            _sync_acc_excel_fingerprint()
            try:
                ref_g_fp = config_mgr.compute_global_excel_fingerprint()
                if ref_g_fp:
                    account_ready_times["__excel_fingerprint__"] = ref_g_fp
            except Exception:
                pass
            persist_recovery_checkpoint(base_dir, cycle_count, account_ready_times, active_account_id="")

    # === 実行モード判定 (1窓〜最大20窓同時並列実行 / 低スペPC超軽量モード時は1窓固定) ===
    env_concurrent = os.environ.get("TOOL_MAX_CONCURRENT", "").strip()
    global_max_concurrent = 1
    if low_spec_mode:
        global_max_concurrent = 1
    elif env_concurrent.isdigit() and 1 <= int(env_concurrent) <= 20:
        global_max_concurrent = int(env_concurrent)
    else:
        global_max_concurrent = config_mgr.load_max_concurrent()

    log("")
    if low_spec_mode:
        log("🪶 【低スペPC超軽量モード ON】 1窓固定・メディア通信遮断・軽量Chromiumフラグ・キャッシュ自動掃除・60秒以上待機時ブラウザ自動終了を有効化")
    warmup_label = {
        "always": "起動時＋待機中 (推奨)",
        "startup_only": "起動時のみ (待機中OFF)",
        "wait_only": "待機中のみ (＋移行直後)",
        "migration": "移行直後のみ",
        "off": "OFF",
    }.get(startup_warmup_mode, startup_warmup_mode)
    log(
        f"🛡️ 【検知・ログアウト対策状態】 "
        f"画面表示: {'OFF (ヘッドレス)' if headless_mode else 'ON (推奨)'} | "
        f"同時稼働ガード: {'ON' if simultaneous_guard else 'OFF'} | "
        f"ステルス/JST/WebRTC整合: {'ON' if stealth_env_guard else 'OFF'} | "
        f"ウォームアップ: {warmup_label}"
    )
    log(f"🪟 【ブラウザ起動モード】: {f'⚡ {global_max_concurrent}窓同時並列実行モード (最大{global_max_concurrent}アカウント同時進行 / 待機中枠譲渡ON)' if global_max_concurrent > 1 else '🔒 1窓完全ローテーションモード (1画面ずつ順番・最短待ち優先スケジューラ)'}")

    if global_max_concurrent == 1:
        log("📋 【非ブロッキング・最短待ち優先スケジューラ】稼働時間帯＆健全性を確認し、待機完了済みのアカウントから即座に順次実行します。")
        pending = []
        for acc_idx, acc in enumerate(accounts, start=1):
            clean_id, _ = _extract_clean_id_from_row(acc, acc_idx)
            if not clean_id:
                continue
            acc_t_path = config_mgr.get_target_path_for_account(clean_id)
            acc_s = config_mgr.load_account_settings(clean_id, target_path_override=acc_t_path, fallback_acc=acc)
            ah_spec = str(acc_s.get("active_hours", "") or get_acc_val(acc, ["投稿時間", "稼働時間帯", "稼働時間", "営業時間", "実行時間帯", "activehours"], "") or "").strip()
            e_mins = [cfg.get("min_interval", 300.0) for cfg in (acc_s.get("actions") or {}).values() if cfg.get("enabled")]
            e_maxs = [cfg.get("max_interval", 900.0) for cfg in (acc_s.get("actions") or {}).values() if cfg.get("enabled")]
            sb_days_val = (acc_s.get("safety_guard") or {}).get("shadowban_cooldown_days", 7.0)
            sb_days_eff = max(0.0, float(7.0 if sb_days_val is None else sb_days_val))
            if not acc_s.get("common_sheet_found"):
                for _dk in ("reply", "quote", "dm"):
                    _pd = (acc_s.get("per_action") or {}).get(_dk)
                    if isinstance(_pd, dict) and (_pd.get("action") or {}).get("enabled"):
                        _sd = (_pd.get("safety_guard") or {}).get("shadowban_cooldown_days")
                        if _sd is not None:
                            sb_days_eff = max(0.0, float(_sd))
                            break
            dm_inc_on = bool((((acc_s.get("per_action") or {}).get("dm") or {}).get("incoming_reply") or {}).get("enabled", False))
            dm_on_sched = bool((acc_s.get("actions") or {}).get("dm", {}).get("enabled", False)) or dm_inc_on
            pending.append({
                "acc": acc,
                "acc_idx": acc_idx,
                "clean_id": clean_id,
                "active_hours": ah_spec,
                "min_sec": min(e_mins) if e_mins else 300.0,
                "max_sec": max(e_maxs) if e_maxs else 900.0,
                "auto_delete": acc_s.get("auto_delete", {}),
                "acc_db": DatabaseManager(get_account_db_path(base_dir, clean_id)),
                "dm_enabled": dm_on_sched,
                "shadowban_days": sb_days_eff,
            })

        log(f"   📋 【1窓スケジューラ待機キュー】実行予定: {len(pending)}個 ({', '.join('@' + it['clean_id'] for it in pending)})")
        all_scheduler_items = list(pending)

        while pending:
            check_app_termination(base_dir)
            check_pause_state("スケジューラ待機")
            now_ts = time.time()
            eligible = []
            still_pending = []
            delete_only_flags = {}
            for item in pending:
                cid = item["clean_id"]
                is_paused, p_info = health_mgr.is_paused(cid, now_ts=now_ts)
                if is_paused:
                    rem_m = max(1, int((float(p_info.get("paused_until") or 0) - now_ts) // 60) + 1)
                    log(f"⛔ [自動休止スキップ] アカウント [@{cid}] は一時休止中のため今回スキップします（残り約{rem_m}分 / 理由: {p_info.get('pause_reason', '異常検知')}）")
                    continue
                sb_cd, sb_info_sch = health_mgr.get_shadowban_state(cid, cooldown_days_override=item.get("shadowban_days", 7.0), now_ts=now_ts)
                if sb_cd and not item.get("dm_enabled", False):
                    rem_sec_s = float(sb_info_sch.get("remaining_sec") or 0.0)
                    rem_h_total = max(1, int(rem_sec_s // 3600) + 1)
                    rem_str = f"{rem_h_total // 24}日{rem_h_total % 24}時間" if rem_h_total >= 24 else f"{rem_h_total}時間"
                    log(f"🛡️ [シャドウバン放置スキップ] アカウント [@{cid}] は復旧待機期間中です（残り約{rem_str} / DMモードOFFのため放置中）")
                    continue
                ok_hr, wait_hr = is_within_active_hours(item["active_hours"])
                if not ok_hr:
                    log(f"🌙 [稼働時間外スキップ] アカウント [@{cid}] は稼働時間帯 ({item['active_hours']}) 外のため今回スキップします（次回開始まで約{max(1, wait_hr // 60)}分）")
                    continue
                normal_ready_at = account_ready_times.get(cid, 0.0)
                eff_ready_at, is_del_only = compute_effective_ready_at(
                    normal_ready_at,
                    item.get("auto_delete") or {},
                    item.get("acc_db"),
                    now_ts=now_ts,
                )
                delete_only_flags[(cid, item["acc_idx"])] = is_del_only
                eligible.append((eff_ready_at, item["acc_idx"], item))
                still_pending.append(item)

            pending = still_pending
            if not eligible:
                break

            # 準備完了済み (ready_at <= now) を最優先。自動リカバリ再開対象があれば最優先で続きから再開
            recovery_priority_id = str(account_ready_times.pop("__recovery_priority_account__", "") or "")
            chosen_tuple = None
            if recovery_priority_id:
                for cand in eligible:
                    if cand[2]["clean_id"] == recovery_priority_id and cand[0] <= now_ts:
                        chosen_tuple = cand
                        break
            if chosen_tuple is None:
                chosen_tuple = select_ready_first_candidate(eligible, now_ts)
            chosen_ready_at, chosen_idx, chosen_item = chosen_tuple
            chosen_is_del_only = bool(delete_only_flags.get((chosen_item["clean_id"], chosen_idx), False))
            remaining_wait = chosen_ready_at - time.time()

            # この周回で既に実行済みアカウントの中に、未実行アカウントよりも早く準備完了するアカウントがあれば
            # 今すぐ周回を区切って最短待機アカウントを優先する（例: 4時間待ちアカウントが60秒待機アカウントを塞ぐのを防止）
            if remaining_wait > 1.0:
                sooner_already_ran = None
                for other_it in all_scheduler_items:
                    ocid = other_it["clean_id"]
                    if ocid == chosen_item["clean_id"]:
                        continue
                    if any(p["clean_id"] == ocid for p in pending):
                        continue
                    if health_mgr.is_paused(ocid, now_ts=now_ts)[0]:
                        continue
                    if (
                        not other_it.get("dm_enabled", False)
                        and health_mgr.get_shadowban_state(ocid, cooldown_days_override=other_it.get("shadowban_days", 7.0), now_ts=now_ts)[0]
                    ):
                        continue
                    if not is_within_active_hours(other_it["active_hours"])[0]:
                        continue
                    o_ready, _ = compute_effective_ready_at(
                        account_ready_times.get(ocid, 0.0),
                        other_it.get("auto_delete") or {},
                        other_it.get("acc_db"),
                        now_ts=now_ts,
                    )
                    if o_ready + 1.0 < chosen_ready_at:
                        sooner_already_ran = (ocid, max(0.0, o_ready - now_ts))
                        break
                if sooner_already_ran is not None:
                    s_cid, s_rem = sooner_already_ran
                    log(f"🔄 【最短待ち優先切替】@{chosen_item['clean_id']} より先に @{s_cid}（あと約{s_rem:.0f}秒）が準備完了となるため、この周回を区切って優先起動へ切り替えます。")
                    break

            if remaining_wait > 0:
                wait_ctx = f"第{cycle_count}周回 自動削除期限待機" if chosen_is_del_only else f"第{cycle_count}周回 最短待ち優先"
                log(f"⏳ [{'自動削除期限待機' if chosen_is_del_only else '最短待ち優先'}] 実行可能な他アカウントがないため、最短待機アカウント [@{chosen_item['clean_id']}] の{'自動削除予定時刻' if chosen_is_del_only else '準備完了'}まで {remaining_wait:.1f} 秒待機します...")
                wait_for_account_interval(
                    chosen_item["clean_id"],
                    remaining_wait,
                    chosen_item["min_sec"],
                    chosen_item["max_sec"],
                    base_dir,
                    wait_ctx,
                    account_ready_times=account_ready_times,
                )
            else:
                log(f"⚡ [{'自動削除即時起動' if chosen_is_del_only else '即時起動'}] アカウント [@{chosen_item['clean_id']}] は準備完了済みのため待ち時間0秒で開始します（残り待機キュー: {len(pending) - 1}件）")

            if not chosen_is_del_only:
                pending = [it for it in pending if it["clean_id"] != chosen_item["clean_id"] or it["acc_idx"] != chosen_idx]

            def _has_other_sooner_account(target_wake_ts: float, cur_cid: str = chosen_item["clean_id"]) -> bool:
                chk_now = time.time()
                for other_it in all_scheduler_items:
                    ocid = other_it["clean_id"]
                    if ocid == cur_cid:
                        continue
                    if health_mgr.is_paused(ocid, now_ts=chk_now)[0]:
                        continue
                    if (
                        not other_it.get("dm_enabled", False)
                        and health_mgr.get_shadowban_state(ocid, cooldown_days_override=other_it.get("shadowban_days", 7.0), now_ts=chk_now)[0]
                    ):
                        continue
                    if not is_within_active_hours(other_it["active_hours"])[0]:
                        continue
                    o_in_pending = any(p["clean_id"] == ocid for p in pending)
                    o_ready, _ = compute_effective_ready_at(
                        account_ready_times.get(ocid, 0.0),
                        other_it.get("auto_delete") or {},
                        other_it.get("acc_db"),
                        now_ts=chk_now,
                    )
                    if o_in_pending or o_ready < target_wake_ts:
                        if o_ready < target_wake_ts:
                            return True
                return False

            process_single_account(
                chosen_item["acc"],
                chosen_idx,
                total_acc_count,
                active_slot=1,
                slot_semaphore=None,
                skip_interval_wait=True,
                delete_only_mode=chosen_is_del_only,
                has_other_sooner_fn=_has_other_sooner_account,
            )
    else:
        log(f"⚡ 【{global_max_concurrent}窓同時並列実行】時間が被ったアカウントは最大{global_max_concurrent}画面まで同時に独立ブラウザ（独立Cookie/独立DB/独立ログ）で並行稼働します。")
        log(f"   ※{global_max_concurrent}枠が埋まっている場合は待機キューでスタンバイし、稼働中アカウントの待機時間（15秒以上）で枠が譲渡された瞬間に即座に起動します。")
        slot_semaphore = threading.Semaphore(global_max_concurrent)
        # 待機時間到来順（準備完了済み優先）でスレッド投入
        ordered_accs = sorted(
            enumerate(accounts, start=1),
            key=lambda pair: account_ready_times.get(_extract_clean_id_from_row(pair[1], pair[0])[0], 0.0),
        )
        threads = []
        for acc_idx, acc in ordered_accs:
            t = threading.Thread(
                target=process_single_account,
                args=(acc, acc_idx, total_acc_count, ((acc_idx - 1) % global_max_concurrent) + 1, slot_semaphore, False),
                name=f"Thread-Acc-{acc_idx}"
            )
            threads.append(t)
            t.start()
            time.sleep(0.5)

        for t in threads:
            t.join()

    account_ready_times["__last_cycle_executed__"] = cycle_executed_count
    try:
        fin_fp = config_mgr.compute_global_excel_fingerprint()
        if fin_fp:
            account_ready_times["__excel_fingerprint__"] = fin_fp
    except Exception:
        pass
    log(f"\n🏁 【第 {cycle_count} 周回 完了】 今回の巡回対象アカウント処理がすべて完了しました (実行: {cycle_executed_count}件)。")
    return cycle_min_sec, cycle_max_sec

def main():
    print("=" * 65)
    print("  X (Twitter) 自動DM・リプライ・送信ツール Pro - Windows版")
    print("  Playwright x 人間らしいタイピング x ベジェ曲線 x BAN対策")
    print("  ★ 無限ループ巡回モード: 1周終了後に待機秒数待機し、自動継続実行")
    print("=" * 65)

    base_dir = get_base_dir()
    _start_heartbeat_writer_thread(base_dir)
    os.makedirs(os.path.join(base_dir, "スクショフォルダ"), exist_ok=True)
    account_config_path = os.path.join(base_dir, "アカウント情報.xlsx")
    default_target_path = os.path.join(base_dir, "アカウント名.xlsx")
    if not os.path.exists(default_target_path):
        default_target_path = os.path.join(base_dir, "アカウント名情報.xlsx")
    config_mgr = ConfigManager(account_config_path, default_target_path, base_dir=base_dir)

    # アカウント情報に登録されているアカウント名.xlsx (例: wqwq1320.xlsx) を最優先で探索・設定
    target_list_path = default_target_path
    try:
        accs = config_mgr.load_accounts()
        startup_acc_ids = []
        for idx_s, a in enumerate(accs, start=1):
            aid = normalize_screen_name(str(a.get("アカウントID", "") or a.get("アカウント名", "") or a.get("ユーザー名", "") or ""))
            if aid:
                startup_acc_ids.append(f"{idx_s}.@{aid}")
                if target_list_path == default_target_path:
                    p = config_mgr.get_target_path_for_account(aid)
                    if p and os.path.exists(p):
                        target_list_path = p
                        config_mgr.target_list_path = p
        print(
            f"👥 【起動時登録アカウント数】合計 {len(accs)}個"
            + (f" ({', '.join(startup_acc_ids)})" if startup_acc_ids else ""),
            flush=True,
        )
    except Exception:
        pass
    db_path = os.path.join(base_dir, "アカウント名.db")
    db_mgr = DatabaseManager(db_path)

    account_ready_times = {}
    cycle_count = 0
    try:
        config_mgr.repair_all_excel_styles_if_needed()
    except Exception:
        pass
    global_excel_fp = ""
    try:
        global_excel_fp = config_mgr.compute_global_excel_fingerprint()
    except Exception:
        global_excel_fp = ""
    if global_excel_fp:
        account_ready_times["__excel_fingerprint__"] = global_excel_fp

    is_recovery_boot = os.environ.get("TOOL_RESUMED_FROM_RECOVERY", "").strip() == "1"
    rec_state = load_runtime_recovery_state(base_dir)
    rec_updated = float(rec_state.get("updated_at") or 0.0) if isinstance(rec_state, dict) else 0.0
    now_boot = time.time()
    should_restore = isinstance(rec_state, dict) and bool(rec_state) and (
        (rec_updated <= 0.0) or ((now_boot - rec_updated) < 7 * 86400.0)
    )
    if should_restore:
        try:
            saved_cyc = int(rec_state.get("cycle_count") or 0)
            saved_excel_fp = str(rec_state.get("excel_fingerprint") or "")
            excel_changed_since_save = bool(global_excel_fp and saved_excel_fp != global_excel_fp)
            is_unclean_recovery = is_recovery_boot or (not rec_state.get("clean_stopped", True))

            restored_waits = 0
            for rk, rv in (rec_state.get("account_ready_times") or {}).items():
                if isinstance(rv, (int, float)) and float(rv) > now_boot:
                    account_ready_times[str(rk)] = float(rv)
                    restored_waits += 1
            restored_pending_waits = {}
            for pk, pv in (rec_state.get("pending_waits") or {}).items():
                if isinstance(pv, dict) and float(pv.get("wake_at") or 0.0) > now_boot:
                    restored_pending_waits[str(pk)] = dict(pv)
            if restored_pending_waits:
                account_ready_times["__pending_waits__"] = restored_pending_waits

            restored_cursors = {}
            restored_progress = {}
            if not excel_changed_since_save:
                for ck, cv in (rec_state.get("resume_cursors") or {}).items():
                    if isinstance(cv, (list, tuple)) and len(cv) >= 2:
                        restored_cursors[str(ck)] = (str(cv[0]), int(cv[1]))
                if restored_cursors:
                    account_ready_times["__resume_cursors__"] = restored_cursors
                for mk, mv in (rec_state.get("mode_progress") or {}).items():
                    if isinstance(mv, dict):
                        mv_copy = dict(mv)
                        # 通常停止からの再起動では古い残ターゲットを引き継がず、必ず最新の検索/URLから収集し直す
                        if not is_unclean_recovery:
                            mv_copy["remaining_targets"] = []
                        restored_progress[str(mk)] = mv_copy
                if restored_progress:
                    account_ready_times["__mode_progress__"] = restored_progress
                active_rec_acc = str(rec_state.get("active_account_id") or "")
                if active_rec_acc and (is_unclean_recovery or (active_rec_acc in restored_cursors) or (active_rec_acc in restored_progress)):
                    account_ready_times["__recovery_priority_account__"] = active_rec_acc

            if saved_cyc > 0:
                if (not excel_changed_since_save) and (is_unclean_recovery or restored_cursors or restored_progress or restored_pending_waits):
                    cycle_count = max(0, saved_cyc - 1)
                else:
                    cycle_count = max(0, saved_cyc)

            if excel_changed_since_save:
                log("🔄 【Excel変更検知】前回終了後にExcelの削除・切り抜き・移動・編集が行われたため、前回の途中再開位置・残ターゲットを引き継がず最新Excelから開始します（各待機時間・削除予約は維持）。")
            elif restored_waits or restored_pending_waits or restored_cursors or restored_progress or is_recovery_boot:
                boot_kind = "自動リカバリ再開" if is_unclean_recovery else "状態引継ぎ再開"
                details = []
                if restored_waits:
                    details.append(f"アカウント実行待機: {restored_waits}件")
                if restored_pending_waits:
                    details.append(f"ターゲット/連続待機引継ぎ: {len(restored_pending_waits)}件")
                if restored_cursors or restored_progress:
                    details.append(f"途中モード/待機状態引継ぎ: {max(len(restored_cursors), len(restored_progress))}件")
                log(
                    f"🔄 【{boot_kind}】前回の待機時間・再開位置を引き継ぎます（"
                    + (" / ".join(details) if details else f"第{max(1, saved_cyc)}周回")
                    + " / 送信済みDB自動除外・URL/検索履歴DBも維持）。"
                )
        except Exception as rec_err:
            log(f"ℹ️ 状態復元スキップ（通常開始）: {rec_err}")

    sync_wait_reset_from_disk(base_dir, account_ready_times=account_ready_times, force=True)

    # 起動時に保存されている自動削除・解除の待機対象も確認・ログ表示
    try:
        db_dir_boot = get_db_dir(base_dir)
        pending_del_total = 0
        nearest_del_at = None
        if os.path.isdir(db_dir_boot):
            for fname in sorted(os.listdir(db_dir_boot)):
                if fname.lower().endswith(".db"):
                    try:
                        adm = DatabaseManager(os.path.join(db_dir_boot, fname))
                        rows = adm.fetch_pending_auto_delete_summary(limit=200)
                        pending_del_total += len(rows)
                        for dr in rows:
                            sat = float(dr.get("scheduled_delete_at") or 0.0)
                            if sat > 0.0 and (nearest_del_at is None or sat < nearest_del_at):
                                nearest_del_at = sat
                    except Exception:
                        pass
        if pending_del_total > 0:
            rem_near = max(0, int(round((nearest_del_at or now_boot) - now_boot)))
            near_lbl = "期限到来済み(即時対象)" if rem_near <= 0 else f"最短あと{rem_near}秒"
            log(f"🧹 【削除予約引継ぎ】自動削除・解除の待機対象 {pending_del_total}件 をDBから引き継ぎました（{near_lbl}）。")
    except Exception:
        pass

    persist_recovery_checkpoint(base_dir, max(1, cycle_count + 1), account_ready_times, active_account_id="")

    while True:
        cycle_count += 1
        log("")
        log(f"{'#'*65}")
        log(f"🔄 【第 {cycle_count} 周回 巡回開始】 設定ファイル・ターゲットを読み込んで実行します (無限ループ稼働中)")
        log(f"   💡 提案1: 最短待ち優先1窓ローテ / 提案2: メディア通信遮断 / 稼働時間帯・自動休止対応")
        log(f"{'#'*65}")

        try:
            cycle_min_sec, cycle_max_sec = run_single_cycle(config_mgr, db_mgr, base_dir, cycle_count, account_ready_times)
        except Exception as cycle_err:
            log(f"⚠️ 第 {cycle_count} 周回中に予期せぬエラーが発生しました: {cycle_err}。")
            traceback.print_exc()

        executed_cnt = int(account_ready_times.pop("__last_cycle_executed__", 0) or 0)
        if executed_cnt == 0:
            idle_sec = 60.0
            log(f"💤 現在稼働可能なアカウントがない（稼働時間外または自動休止中）ため、CPU負荷0%で {idle_sec:.0f}秒後に再チェックします...")
            idle_start = time.time()
            while time.time() - idle_start < idle_sec:
                if was_wait_reset_since(base_dir, idle_start, account_ready_times):
                    log("⚡ 【待機時間リセット検知】アイドル待機を終了して即座に次の確認へ進みます。")
                    break
                touch_runtime_activity("waiting", "アイドル待機中")
                check_app_termination(base_dir)
                check_pause_state("アイドル待機中")
                time.sleep(1.0)
        else:
            log("")
            log(f"{'='*65}")
            log(f"🏁 【第 {cycle_count} 周回 完了】 すべてのアカウントの処理が一巡しました。")
            log(f"💡 ※ 自動で無限ループ巡回を継続します。各アカウントの設定待機時間が来たら順次自動起動します。")
            log(f"{'='*65}")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n🛑 ユーザー操作（Ctrl+C または停止命令）により自動実行を停止しました。")
    except Exception as e:
        print(f"\n致命的なエラーが発生しました: {e}")
        traceback.print_exc()
    finally:
        # コマンドプロンプト直接起動時のみキー待ち、GUI・パイプ実行時は即座に終了してEOFErrorを回避
        try:
            if sys.stdin and hasattr(sys.stdin, "isatty") and sys.stdin.isatty():
                print("\n" + "=" * 65)
                input("処理が終了しました。Enterキーを押すとウィンドウを閉じます...")
        except (EOFError, KeyboardInterrupt, Exception):
            pass
