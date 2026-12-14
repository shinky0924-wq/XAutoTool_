"""
Playwright ブラウザ自動操縦コントローラー
- 単一タブ動作（不要な新規タブを防止）
- Cookieログイン (auth_token)
- ベジェ曲線風のマウス移動＆ホバー
- 人間らしいタイピング（速度ゆらぎ＋句読点小休止）
- DM拒否・鍵アカウントの確実な検知＆スキップ
"""

import sys
import os
import re
import time
import random
import math
import shutil
import subprocess
import json
import socket
import platform
import getpass
import hashlib

# Windows CP932 / Emoji UnicodeEncodeError 対策
if sys.platform == "win32":
    try:
        if sys.stdout is not None:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if sys.stderr is not None:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# 他PC配布（Python/Playwright未導入PC）対応: 同梱Chromiumブラウザの自動検知
def _setup_bundled_browsers():
    if "PLAYWRIGHT_BROWSERS_PATH" in os.environ and os.path.exists(os.environ["PLAYWRIGHT_BROWSERS_PATH"]):
        return
    d = os.path.dirname(os.path.abspath(__file__))
    base_dir = os.path.dirname(d) if os.path.basename(d) in ("_app", "python") else d
    env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
    app_dir = os.path.dirname(sys.executable) if getattr(sys, 'frozen', False) else (os.path.normpath(env_dir) if (env_dir and os.path.isdir(env_dir)) else base_dir)
    candidates = [
        os.path.join(app_dir, "_internal", "ms-playwright"),
        os.path.join(app_dir, "browsers"),
        os.path.join(app_dir, "_internal", "browsers"),
        os.path.join(base_dir, "_internal", "ms-playwright"),
        os.path.join(base_dir, "browsers"),
        os.path.join(os.path.dirname(app_dir), "_internal", "ms-playwright"),
        os.path.join(os.path.dirname(app_dir), "browsers"),
        os.path.join(os.path.dirname(base_dir), "_internal", "ms-playwright"),
    ]
    for c in candidates:
        if os.path.isdir(c):
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = c
            break

_setup_bundled_browsers()

from playwright.sync_api import sync_playwright, Page, BrowserContext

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


def normalize_media_block_mode(val, default: str = "2") -> str:
    """
    通信軽量化・ブロック方式を正規化:
      '2' = 安全軽量（推奨初期値: タイムラインの画像・動画のみ遮断 / Webフォント・UIアイコンは通常読込）
      '1' = 全遮断（画像・動画・Webフォント等をすべて遮断）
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
    raw = str(val).strip()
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

def extract_display_name_from_text(raw_name: str, target_screen_name: str = "", fallback_to_id: bool = False) -> str:
    """
    アカウントの表示名（アカウント名）を抽出し、{name}さん に適した自然な呼称に整形
    """
    clean_target = target_screen_name.lstrip("@").strip().lower()
    val = str(raw_name or "").strip()
    if not val or val.lstrip("@").strip().lower() == clean_target:
        return target_screen_name.lstrip("@").strip() if fallback_to_id else ""
    
    if val.startswith("@") and not any(sep in val for sep in ["｜", "|", "【", "◆", "★", "■", "／", "/"]):
        val = val.lstrip("@").strip()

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
    - {name}, {名前}, {アカウント名}: 自然な表示名（例: "限界OLちゃん", "山田太郎", "田中"）
    - {full_name}, {表示名}: 完全な表示名
    - {id}, {ユーザー名}: ユーザーID（@なし）
    - {mention}: メンション（@あり）
    - preserve_unresolved: Trueの場合、display_nameが未確定なら{name}等を置換せずに保持
    """
    if not template:
        return ""
    clean_id = screen_name.lstrip("@").strip()
    clean_name = extract_display_name_from_text(display_name, clean_id, fallback_to_id=not preserve_unresolved)
    
    full_disp = str(display_name or "").strip()
    if full_disp.lstrip("@").lower() == clean_id.lower():
        full_disp = "" if preserve_unresolved else clean_id

    res = template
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

    res = re.sub(r'さんさん(?=[^w]|$)', 'さん', res)
    res = re.sub(r'様様(?=[^w]|$)', '様', res)
    return res

_SAFE_CACHE_REL_DIRS = (
    "Cache",
    "Cache_Data",
    "Code Cache",
    "GPUCache",
    "DawnCache",
    "DawnGraphiteCache",
    "DawnWebGPUCache",
    "GraphiteDawnCache",
    "GrShaderCache",
    "ShaderCache",
    "Crashpad",
    "BrowserMetrics",
    "component_crx_cache",
    "extensions_crx_cache",
    os.path.join("Service Worker", "CacheStorage"),
    os.path.join("Service Worker", "ScriptCache"),
)


def cleanup_profile_cache(profile_dir: str, logger=None) -> tuple[int, int]:
    """
    browser_profiles/<account> 内の不要キャッシュのみを安全に削除する。
    ※ Cookies / Network/Cookies / Local Storage / IndexedDB (暗号化DM鍵) /
      Session Storage / Preferences / storage_state.json は絶対に削除しない。
    戻り値: (削減バイト数, 削除ファイル数)
    """
    if not profile_dir or not os.path.isdir(profile_dir):
        return 0, 0

    scan_roots = [profile_dir]
    default_dir = os.path.join(profile_dir, "Default")
    if os.path.isdir(default_dir):
        scan_roots.append(default_dir)
    try:
        for entry in os.listdir(profile_dir):
            if entry.startswith("Profile "):
                p = os.path.join(profile_dir, entry)
                if os.path.isdir(p):
                    scan_roots.append(p)
    except Exception:
        pass

    freed_bytes = 0
    deleted_files = 0
    for root_dir in scan_roots:
        for rel_cache in _SAFE_CACHE_REL_DIRS:
            cache_path = os.path.join(root_dir, rel_cache)
            if not os.path.isdir(cache_path):
                continue
            for walk_root, dirs, files in os.walk(cache_path, topdown=False):
                for fname in files:
                    fpath = os.path.join(walk_root, fname)
                    try:
                        fsize = os.path.getsize(fpath)
                    except Exception:
                        fsize = 0
                    try:
                        os.remove(fpath)
                        freed_bytes += fsize
                        deleted_files += 1
                    except Exception:
                        pass
                for dname in dirs:
                    dpath = os.path.join(walk_root, dname)
                    try:
                        os.rmdir(dpath)
                    except Exception:
                        pass
            try:
                if os.path.isdir(cache_path) and not os.listdir(cache_path):
                    os.rmdir(cache_path)
            except Exception:
                pass

    if logger and freed_bytes > 0:
        mb = freed_bytes / (1024 * 1024)
        prof_name = os.path.basename(os.path.normpath(profile_dir))
        logger(f"🧹 [キャッシュ掃除] @{prof_name}: 不要キャッシュ {mb:.1f} MB ({deleted_files}ファイル) を解放（ログインCookie保持）")
    return freed_bytes, deleted_files


def sanitize_chrome_profile_exit_state(profile_dir: str):
    """Chrome再起動時に右上の『Restore pages? / ページを復元しますか？』が出ないようにPreferencesおよびLocal Stateの終了状態をNormalへ正規化"""
    if not profile_dir or not os.path.isdir(profile_dir):
        return
    pref_candidates = [
        os.path.join(profile_dir, "Preferences"),
        os.path.join(profile_dir, "Default", "Preferences"),
    ]
    try:
        for entry in os.listdir(profile_dir):
            if entry.startswith("Profile "):
                pref_candidates.append(os.path.join(profile_dir, entry, "Preferences"))
    except Exception:
        pass
    seen_prefs = set()
    for pref_path in pref_candidates:
        if pref_path in seen_prefs or not os.path.isfile(pref_path):
            continue
        seen_prefs.add(pref_path)
        try:
            with open(pref_path, "r", encoding="utf-8", errors="ignore") as f:
                raw_txt = f.read()
            if not raw_txt.strip():
                continue
            data = json.loads(raw_txt)
            if not isinstance(data, dict):
                continue
            changed = False
            prof_obj = data.get("profile")
            if not isinstance(prof_obj, dict):
                prof_obj = {}
                data["profile"] = prof_obj
            if prof_obj.get("exit_type") != "Normal":
                prof_obj["exit_type"] = "Normal"
                changed = True
            if prof_obj.get("exited_cleanly") is not True:
                prof_obj["exited_cleanly"] = True
                changed = True
            if changed:
                tmp_path = f"{pref_path}.tmp"
                with open(tmp_path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
                os.replace(tmp_path, pref_path)
        except Exception:
            pass

    local_state_path = os.path.join(profile_dir, "Local State")
    if os.path.isfile(local_state_path):
        try:
            with open(local_state_path, "r", encoding="utf-8", errors="ignore") as f:
                raw_ls = f.read()
            if raw_ls.strip():
                ls_data = json.loads(raw_ls)
                if isinstance(ls_data, dict):
                    uem = ls_data.get("user_experience_metrics")
                    if not isinstance(uem, dict):
                        uem = {}
                        ls_data["user_experience_metrics"] = uem
                    stab = uem.get("stability")
                    if not isinstance(stab, dict):
                        stab = {}
                        uem["stability"] = stab
                    if stab.get("exited_cleanly") is not True:
                        stab["exited_cleanly"] = True
                        tmp_ls = f"{local_state_path}.tmp"
                        with open(tmp_ls, "w", encoding="utf-8") as f:
                            json.dump(ls_data, f, ensure_ascii=False, separators=(",", ":"))
                        os.replace(tmp_ls, local_state_path)
        except Exception:
            pass


def cleanup_all_profiles_cache(base_dir: str, logger=None) -> tuple[int, int, int]:
    """browser_profiles 配下の全アカウントキャッシュを一括掃除 -> (アカウント数, 合計解放バイト, 合計ファイル数)"""
    profiles_root = os.path.join(base_dir, "browser_profiles")
    if not os.path.isdir(profiles_root):
        return 0, 0, 0
    total_profiles = 0
    total_bytes = 0
    total_files = 0
    try:
        for entry in sorted(os.listdir(profiles_root)):
            prof_dir = os.path.join(profiles_root, entry)
            if os.path.isdir(prof_dir):
                total_profiles += 1
                b, c = cleanup_profile_cache(prof_dir, logger=logger)
                total_bytes += b
                total_files += c
    except Exception:
        pass
    return total_profiles, total_bytes, total_files


PORTABLE_SESSION_FILENAME = "portable_session.json"
HOST_FINGERPRINT_FILENAME = "fingerprint.json"
PORTABLE_REBIND_FLAG = ".portable_needs_rebind"
PORTABLE_WARMUP_FLAG = ".portable_needs_warmup"
ACTIVE_SESSION_LOCK_FILENAME = ".active_session.lock"
_LOCK_FILENAMES = ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile")

_DESKTOP_VIEWPORT_WIDTHS = (1248, 1264, 1280, 1296, 1312, 1328, 1344, 1360, 1376, 1392, 1408, 1424)
_DESKTOP_VIEWPORT_HEIGHTS = (848, 864, 880, 896, 904, 920, 936, 952)


def _is_pid_running(pid: int) -> bool:
    """指定PIDのプロセスが現在稼働中か確認"""
    try:
        pid_int = int(pid)
        if pid_int <= 0:
            return False
    except Exception:
        return False

    if sys.platform == "win32":
        try:
            import ctypes
            SYNCHRONIZE = 0x00100000
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            handle = ctypes.windll.kernel32.OpenProcess(SYNCHRONIZE | PROCESS_QUERY_LIMITED_INFORMATION, False, pid_int)
            if not handle:
                return False
            try:
                exit_code = ctypes.c_ulong(0)
                if ctypes.windll.kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                    STILL_ACTIVE = 259
                    return exit_code.value == STILL_ACTIVE
                return True
            finally:
                ctypes.windll.kernel32.CloseHandle(handle)
        except Exception:
            return False
    try:
        os.kill(pid_int, 0)
        return True
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False


def acquire_profile_session_lock(profile_dir: str, account_id: str = "", guard_enabled: bool = True) -> tuple[bool, str]:
    """
    プロファイル単位の排他セッションロック (.active_session.lock) を取得。
    同一PCでの多重起動、またはクラウド同期フォルダ経由の別PC同時稼働による強制ログアウトを防止する。
    """
    if not profile_dir:
        return True, ""
    os.makedirs(profile_dir, exist_ok=True)
    lock_path = os.path.join(profile_dir, ACTIVE_SESSION_LOCK_FILENAME)
    cur_host = ""
    try:
        cur_host = socket.gethostname() or ""
    except Exception:
        pass
    cur_pid = os.getpid()

    if os.path.isfile(lock_path):
        try:
            with open(lock_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                data = {}
        except Exception:
            data = {}

        lock_host = str(data.get("hostname") or "").strip()
        lock_pid = data.get("pid")
        lock_started = str(data.get("started_at") or "").strip()
        lock_ts = float(data.get("heartbeat_ts") or 0.0)
        if lock_ts <= 0:
            try:
                lock_ts = os.path.getmtime(lock_path)
            except Exception:
                lock_ts = 0.0
        age_sec = max(0.0, time.time() - lock_ts) if lock_ts > 0 else 999999.0

        conflict_reason = ""
        if lock_host and cur_host and lock_host.lower() == cur_host.lower():
            if lock_pid and int(lock_pid) != cur_pid and _is_pid_running(int(lock_pid)):
                conflict_reason = f"同一PC上で別プロセスが稼働中 (PID:{lock_pid} / 開始:{lock_started})"
        elif lock_host and cur_host and lock_host.lower() != cur_host.lower():
            if age_sec < 900.0:
                conflict_reason = f"別PC/VPS ({lock_host}) で直近稼働中のロックを検知 ({lock_started or '直近'}) — 同時ログインによる強制ログアウト防止"

        if conflict_reason:
            if guard_enabled:
                return False, conflict_reason
            print(f"⚠️ [同時稼働ガードOFF] 競合ロックを検知しましたが続行します: {conflict_reason}", flush=True)

    payload = {
        "pid": cur_pid,
        "hostname": cur_host,
        "account_id": str(account_id or ""),
        "started_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "heartbeat_ts": time.time(),
    }
    try:
        tmp = lock_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp, lock_path)
    except Exception:
        pass
    return True, ""


def release_profile_session_lock(profile_dir: str):
    """自プロセス・自ホストが保持する .active_session.lock のみを安全に解放"""
    if not profile_dir:
        return
    lock_path = os.path.join(profile_dir, ACTIVE_SESSION_LOCK_FILENAME)
    if not os.path.isfile(lock_path):
        return
    try:
        cur_host = (socket.gethostname() or "").strip().lower()
        cur_pid = os.getpid()
        with open(lock_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            l_host = str(data.get("hostname") or "").strip().lower()
            l_pid = data.get("pid")
            if (not l_host or l_host == cur_host) and (not l_pid or int(l_pid) == cur_pid):
                os.remove(lock_path)
    except Exception:
        try:
            os.remove(lock_path)
        except Exception:
            pass


def _get_account_viewport(user_data_dir: str = "", account_id: str = "", stealth_enabled: bool = True) -> dict:
    """アカウントごとに一貫した自然なデスクトップ画面サイズを決定論的に割り当てる（全アカウント画一1280x900回避）"""
    if not stealth_enabled:
        return {"width": 1280, "height": 900}
    seed_key = str(account_id or "").strip().lstrip("@").lower()
    if not seed_key and user_data_dir:
        seed_key = os.path.basename(os.path.normpath(user_data_dir)).lower()
    if not seed_key:
        seed_key = "default_account"
    digest = hashlib.sha256(seed_key.encode("utf-8")).digest()
    w = _DESKTOP_VIEWPORT_WIDTHS[digest[0] % len(_DESKTOP_VIEWPORT_WIDTHS)]
    h = _DESKTOP_VIEWPORT_HEIGHTS[digest[1] % len(_DESKTOP_VIEWPORT_HEIGHTS)]
    return {"width": w, "height": h}


def build_stealth_init_script(stealth_enabled: bool = True) -> str:
    """自動化のJSレベル痕跡（webdriver / languages / plugins / chromeオブジェクト / permissions）を自然に補正"""
    if not stealth_enabled:
        return ""
    return """
    (() => {
        try {
            if (typeof Navigator !== 'undefined' && Navigator.prototype) {
                try {
                    if (navigator.webdriver !== undefined) {
                        Object.defineProperty(Navigator.prototype, 'webdriver', {
                            get: () => undefined,
                            configurable: true,
                        });
                    }
                } catch (_e1) {}
                try {
                    Object.defineProperty(Navigator.prototype, 'language', {
                        get: () => 'ja-JP',
                        configurable: true,
                    });
                    Object.defineProperty(Navigator.prototype, 'languages', {
                        get: () => ['ja-JP', 'ja', 'en-US', 'en'],
                        configurable: true,
                    });
                } catch (_e2) {}
                try {
                    if (!navigator.plugins || navigator.plugins.length === 0) {
                        const fakePlugins = [
                            { name: 'PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' },
                            { name: 'Chrome PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' },
                            { name: 'Chromium PDF Viewer', filename: 'internal-pdf-viewer', description: 'Portable Document Format' },
                        ];
                        Object.defineProperty(Navigator.prototype, 'plugins', {
                            get: () => fakePlugins,
                            configurable: true,
                        });
                    }
                } catch (_e3) {}
            }
            try {
                if (!window.chrome) {
                    Object.defineProperty(window, 'chrome', {
                        value: { runtime: {}, app: { isInstalled: false } },
                        configurable: true,
                    });
                } else if (!window.chrome.runtime) {
                    window.chrome.runtime = {};
                }
            } catch (_e4) {}
            try {
                if (navigator.permissions && typeof navigator.permissions.query === 'function') {
                    const origQuery = navigator.permissions.query.bind(navigator.permissions);
                    navigator.permissions.query = (params) => {
                        if (params && params.name === 'notifications' && typeof Notification !== 'undefined') {
                            return Promise.resolve({ state: Notification.permission === 'default' ? 'prompt' : Notification.permission });
                        }
                        return origQuery(params);
                    };
                }
            } catch (_e5) {}
        } catch (_err) {}
    })();
    """


def get_host_fingerprint() -> dict:
    """現在稼働中のPC/VPSのホスト識別情報を取得（DPAPI暗号化鍵の環境変化検知用）"""
    host = ""
    try:
        host = socket.gethostname() or ""
    except Exception:
        pass
    user = ""
    try:
        user = getpass.getuser() or ""
    except Exception:
        pass
    machine_guid = ""
    if sys.platform == "win32":
        try:
            import winreg
            for flags in (winreg.KEY_READ, winreg.KEY_READ | getattr(winreg, "KEY_WOW64_64KEY", 0)):
                try:
                    with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0, flags) as k:
                        val, _ = winreg.QueryValueEx(k, "MachineGuid")
                        if val:
                            machine_guid = str(val).strip()
                            break
                except OSError:
                    continue
        except Exception:
            pass
    else:
        for mp in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
            try:
                if os.path.isfile(mp):
                    with open(mp, "r", encoding="utf-8", errors="ignore") as f:
                        machine_guid = f.read().strip()
                    if machine_guid:
                        break
            except Exception:
                pass

    guid_hash = hashlib.sha256(machine_guid.encode("utf-8")).hexdigest()[:16] if machine_guid else ""
    fp_raw = "|".join([host.lower(), platform.system().lower(), platform.machine().lower(), user.lower(), guid_hash])
    fp_id = hashlib.sha256(fp_raw.encode("utf-8")).hexdigest()[:32]
    return {
        "fingerprint_id": fp_id,
        "hostname": host,
        "system": platform.system(),
        "machine": platform.machine(),
        "platform": platform.platform(),
        "username": user,
        "machine_guid_hash": guid_hash,
    }


def save_host_fingerprint(profile_dir: str) -> bool:
    """プロファイルディレクトリに現在ホストの指紋ファイル (fingerprint.json) を原子的に保存"""
    if not profile_dir:
        return False
    try:
        os.makedirs(profile_dir, exist_ok=True)
        fp = get_host_fingerprint()
        fp["updated_at"] = time.strftime("%Y-%m-%dT%H:%M:%S")
        fp_path = os.path.join(profile_dir, HOST_FINGERPRINT_FILENAME)
        tmp_path = fp_path + ".tmp"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(fp, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, fp_path)
        return True
    except Exception:
        return False


def has_host_fingerprint_changed(profile_dir: str) -> tuple[bool, str]:
    """保存済み fingerprint.json と現在のホスト環境を比較し、別PC/VPSへの移行有無を判定"""
    if not profile_dir or not os.path.isdir(profile_dir):
        return False, ""
    fp_path = os.path.join(profile_dir, HOST_FINGERPRINT_FILENAME)
    if not os.path.isfile(fp_path):
        return False, ""
    try:
        with open(fp_path, "r", encoding="utf-8") as f:
            saved = json.load(f)
        if not isinstance(saved, dict):
            return False, ""
    except Exception:
        return False, ""

    cur = get_host_fingerprint()
    saved_id = str(saved.get("fingerprint_id") or "").strip()
    if saved_id and cur.get("fingerprint_id") and saved_id != cur["fingerprint_id"]:
        old_host = str(saved.get("hostname") or "unknown")
        new_host = str(cur.get("hostname") or "unknown")
        return True, f"ホスト環境変化 ({old_host} -> {new_host})"
    saved_host = str(saved.get("hostname") or "").strip().lower()
    cur_host = str(cur.get("hostname") or "").strip().lower()
    if saved_host and cur_host and saved_host != cur_host:
        return True, f"ホスト名変化 ({saved_host} -> {cur_host})"
    return False, ""


def cleanup_dpapi_cookies_and_locks(profile_dir: str) -> list[str]:
    """
    別PC/VPS移行時に復号不能・競合の原因となる古い DPAPI Cookies DB とロックファイルを除去。
    ※ portable_session.json / storage_state.json / Local Storage / IndexedDB は保持する。
    """
    removed = []
    if not profile_dir or not os.path.isdir(profile_dir):
        return removed

    for lname in _LOCK_FILENAMES:
        lp = os.path.join(profile_dir, lname)
        if os.path.exists(lp) or os.path.islink(lp):
            try:
                os.remove(lp)
                removed.append(lname)
            except Exception:
                pass

    profile_subdirs = ["Default"]
    try:
        for entry in os.listdir(profile_dir):
            if entry.startswith("Profile ") and os.path.isdir(os.path.join(profile_dir, entry)):
                profile_subdirs.append(entry)
    except Exception:
        pass

    for sub in profile_subdirs:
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


def _has_portable_or_state_cookies(profile_dir: str) -> bool:
    """再バインド用の portable_session.json または storage_state.json に有効なCookieがあるか確認"""
    for fname in (PORTABLE_SESSION_FILENAME, "storage_state.json"):
        p = os.path.join(profile_dir, fname)
        if os.path.isfile(p) and os.path.getsize(p) > 10:
            try:
                with open(p, "r", encoding="utf-8") as f:
                    data = json.load(f)
                cookies = data.get("cookies", []) if isinstance(data, dict) else []
                if isinstance(cookies, list) and len(cookies) > 0:
                    return True
            except Exception:
                pass
    return False


def prepare_profile_rebind_if_needed(profile_dir: str, logger=None) -> tuple[bool, str]:
    """
    ブラウザ起動前に別PC/VPS移行(.portable_needs_rebind または fingerprint.json 変化)を検知し、
    必要なら古い DPAPI Cookies DB とロックファイルを除去して再バインド準備を行う。
    """
    if not profile_dir or not os.path.isdir(profile_dir):
        return False, ""

    rebind_flag = os.path.join(profile_dir, PORTABLE_REBIND_FLAG)
    has_flag = os.path.exists(rebind_flag)
    fp_changed, fp_reason = has_host_fingerprint_changed(profile_dir)

    if has_flag or fp_changed:
        reason = "再バインド予約フラグ(.portable_needs_rebind)" if has_flag else fp_reason
        if fp_changed and not has_flag and not _has_portable_or_state_cookies(profile_dir):
            # ポータブルセッションが無い旧プロファイルコピー時は DPAPI Cookie を消さずに警告のみ
            msg = f"⚠️ [移行検知] {fp_reason} を検知しましたが portable_session.json が未保存のため既存Cookieを保持します"
            if logger:
                logger(msg)
            else:
                print(msg, flush=True)
            return False, reason

        removed = cleanup_dpapi_cookies_and_locks(profile_dir)
        if not has_flag:
            try:
                with open(rebind_flag, "w", encoding="utf-8") as f:
                    json.dump({"reason": fp_reason, "created_at": time.strftime("%Y-%m-%dT%H:%M:%S")}, f, ensure_ascii=False)
            except Exception:
                pass
        warmup_flag = os.path.join(profile_dir, PORTABLE_WARMUP_FLAG)
        if not os.path.exists(warmup_flag):
            try:
                with open(warmup_flag, "w", encoding="utf-8") as f:
                    json.dump({"reason": reason, "created_at": time.strftime("%Y-%m-%dT%H:%M:%S")}, f, ensure_ascii=False)
            except Exception:
                pass
        msg = f"🔄 [DPAPI自動再バインド準備] {reason} を検知 -> 旧DPAPI Cookie/ロック({len(removed)}件)を整理し portable_session.json から復元します"
        if logger:
            logger(msg)
        else:
            print(msg, flush=True)
        return True, reason

    return False, ""


def _evaluate_portable_session_safety(
    url: str,
    cookies: list,
    has_login_btn: bool = False,
    has_logged_in_dom: bool = False,
    has_challenge_ui: bool = False,
    body_text: str = "",
) -> tuple[bool, str]:
    """
    portable_session.json を上書き保存して安全か厳格判定。
    未ログイン・ログアウト・電話番号/SMS認証・アカウントロック/凍結画面のときは絶対に False を返す。
    """
    u = str(url or "").strip().lower()
    if not u or u == "about:blank":
        return False, "ページ未読込(about:blank)"

    blocked_url_markers = (
        "/login",
        "/i/flow/",
        "/logout",
        "/onboarding",
        "/account/access",
        "/account/begin_password_reset",
        "/account/verify",
        "mode=login",
    )
    for marker in blocked_url_markers:
        if marker in u:
            return False, f"ログイン/認証/制限画面URL ({marker})"

    if has_login_btn:
        return False, "未ログイン画面(ログインボタン表示)"

    if has_challenge_ui:
        return False, "追加認証/SMS/電話番号確認入力欄を検知"

    if body_text:
        low_body = body_text.lower()
        blocked_texts = (
            "電話番号を確認",
            "電話番号を追加",
            "sms",
            "確認コード",
            "認証コード",
            "アカウントは凍結されています",
            "あなたのアカウントは凍結されました",
            "アカウントがロックされました",
            "アカウントの一部の機能が制限",
            "verify your phone",
            "confirm your phone",
            "enter your phone",
            "your account is suspended",
            "your account has been locked",
        )
        for bt in blocked_texts:
            if bt.lower() in low_body:
                return False, f"認証・ロック画面文言検知 ({bt})"

    if not isinstance(cookies, list) or len(cookies) == 0:
        return False, "Cookieが空"

    x_cookies = {}
    for c in cookies:
        if not isinstance(c, dict):
            continue
        dom = str(c.get("domain") or "").lower()
        if "x.com" in dom or "twitter.com" in dom:
            name = str(c.get("name") or "").strip()
            val = str(c.get("value") or "").strip()
            if name and val:
                x_cookies[name] = val

    has_auth = bool(x_cookies.get("auth_token")) or (bool(x_cookies.get("ct0")) and bool(x_cookies.get("twid")))
    if not has_auth:
        return False, "X認証Cookie(auth_token / ct0+twid)が未検出"

    is_x_domain = ("x.com" in u or "twitter.com" in u)
    if not has_logged_in_dom and not is_x_domain:
        return False, "X画面外のため保存見送り"

    if not has_logged_in_dom and "x.com/home" not in u and "twitter.com/home" not in u and not x_cookies.get("auth_token"):
        return False, "ログイン済みDOM・auth_token未確認"

    return True, "OK"


def _sanitize_playwright_cookie(c: dict) -> dict | None:
    """Playwright context.add_cookies 用にCookie辞書を安全整形（偽造値は一切追加しない）"""
    if not isinstance(c, dict):
        return None
    name = str(c.get("name") or "").strip()
    value = str(c.get("value") if c.get("value") is not None else "")
    domain = str(c.get("domain") or "").strip()
    if not name or not domain:
        return None
    cleaned = {
        "name": name,
        "value": value,
        "domain": domain,
        "path": str(c.get("path") or "/"),
        "httpOnly": bool(c.get("httpOnly", False)),
        "secure": bool(c.get("secure", False)),
    }
    exp = c.get("expires")
    if isinstance(exp, (int, float)) and exp > 0:
        cleaned["expires"] = float(exp)
    ss = str(c.get("sameSite") or "").strip()
    if ss in ("Strict", "Lax", "None"):
        cleaned["sameSite"] = ss
    return cleaned


class XBrowserController:
    def __init__(
        self,
        headless: bool = False,
        user_data_dir: str = "",
        base_dir: str = "",
        block_media="2",
        preferred_channel: str = "",
        low_spec_mode: bool = None,
        auto_cache_cleanup: bool = True,
        stealth_mode: bool = None,
        simultaneous_guard: bool = None,
        account_id: str = "",
        organic_browsing_enabled: bool = True,
    ):
        self.headless = headless
        self.user_data_dir = user_data_dir
        if not base_dir:
            if getattr(sys, 'frozen', False):
                base_dir = os.path.dirname(sys.executable)
            else:
                env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
                d = os.path.dirname(os.path.abspath(__file__))
                base_dir = os.path.normpath(env_dir) if (env_dir and os.path.isdir(env_dir)) else (os.path.dirname(d) if os.path.basename(d) in ("_app", "python") else d)
        self.base_dir = base_dir
        if low_spec_mode is None:
            low_spec_mode = os.environ.get("TOOL_LOW_SPEC_MODE", "").strip().lower() in ("1", "true", "yes", "on")
        self.low_spec_mode = bool(low_spec_mode)
        if stealth_mode is None:
            stealth_mode = os.environ.get("TOOL_STEALTH_ENV_GUARD", "1").strip().lower() not in ("0", "false", "no", "off")
        self.stealth_mode = bool(stealth_mode)
        if simultaneous_guard is None:
            simultaneous_guard = os.environ.get("TOOL_SIMULTANEOUS_GUARD", "1").strip().lower() not in ("0", "false", "no", "off")
        self.simultaneous_guard = bool(simultaneous_guard)
        self.auto_cache_cleanup = bool(auto_cache_cleanup)
        self.block_media_mode = "1" if self.low_spec_mode else normalize_media_block_mode(block_media, default="2")
        self.block_media = (self.block_media_mode != "0")
        self.preferred_channel = preferred_channel
        self.active_channel = None
        self.current_account_id = str(account_id or "").strip().lstrip("@")
        self.current_passcode = ""
        self.playwright = None
        self.browser = None
        self.context = None
        self.page: Page = None
        self.last_acted_tweet_url = ""
        self.last_created_post_url = ""
        self.last_fetched_media_info = ""
        self._profile_info_cache = {}
        self._profile_snapshot_cache = {}
        self.last_unavailable_reason = ""
        self.last_error_screenshot = ""
        self.last_login_failure_reason = ""
        self.last_login_failure_critical = False
        self.organic_browsing_enabled = bool(organic_browsing_enabled)
        self.rate_limit_detected = False
        self.rate_limit_reason = ""
        self.rate_limit_detected_at = 0.0
        self._safety_hooked_pages = set()
        self._helper_pages = set()
        self._allow_helper_tab_count = 0
        self._last_window_activate_ts = 0.0
        self._recently_read_targets = {}
        self._closing = False

    def reset_rate_limit_flag(self):
        """セッション開始時等にレート制限検知フラグをリセット"""
        self.rate_limit_detected = False
        self.rate_limit_reason = ""
        self.rate_limit_detected_at = 0.0

    def _record_rate_limit(self, reason: str):
        clean_reason = str(reason or "レート制限・操作制限検知").strip()[:220]
        if not self.rate_limit_detected:
            self.rate_limit_detected = True
            self.rate_limit_reason = clean_reason
            self.rate_limit_detected_at = time.time()
            acc_lbl = normalize_screen_name(self.current_account_id or "") or "account"
            print(f"   🚨 [@{acc_lbl}] 【レート制限・操作警告 即座検知】 {clean_reason}", flush=True)
        elif not self.rate_limit_reason:
            self.rate_limit_reason = clean_reason

    def _attach_safety_listeners(self, page: Page):
        """Playwright Responseリスナーを登録し、HTTP 429やX内部APIレート制限エラーを即座検知"""
        if page is None:
            return
        try:
            pid = id(page)
            if pid in self._safety_hooked_pages:
                return
            self._safety_hooked_pages.add(pid)

            def _on_response(resp):
                try:
                    url_l = (resp.url or "").lower()
                    if not any(d in url_l for d in ("x.com", "twitter.com", "/i/api/", "/graphql/", "/1.1/", "/2/")):
                        return
                    status = int(resp.status)
                    if status in (429, 420):
                        self._record_rate_limit(f"HTTP {status} レート制限レスポンス検知 ({resp.url.split('?')[0][:80]})")
                        return
                    is_action_api = any(
                        k in url_l for k in (
                            "createtweet", "favoritetweet", "createfriendship", "dm/new", "dm_conversations",
                            "new2.json", "friendships/create", "favorites/create", "/i/api/"
                        )
                    )
                    if status >= 400 or is_action_api:
                        ct = (resp.headers.get("content-type") or "").lower()
                        if "json" in ct or "javascript" in ct:
                            body_text = ""
                            try:
                                body_text = resp.text()
                            except Exception:
                                return
                            if not body_text or len(body_text) > 120000:
                                return
                            try:
                                data = json.loads(body_text)
                            except Exception:
                                return
                            if isinstance(data, dict):
                                errs = data.get("errors") or []
                                if isinstance(errs, list):
                                    for err_obj in errs[:5]:
                                        if not isinstance(err_obj, dict):
                                            continue
                                        code = err_obj.get("code")
                                        msg = str(err_obj.get("message") or "")
                                        msg_l = msg.lower()
                                        if code in (88, 161, 185, 226, 326, 344):
                                            self._record_rate_limit(f"X API制限コード{code}: {msg[:100]}")
                                            return
                                        if any(kw in msg_l for kw in (
                                            "rate limit", "daily limit", "over the daily",
                                            "looks automated", "unable to follow more people",
                                            "limit for sending", "account is temporarily locked"
                                        )):
                                            self._record_rate_limit(f"X API警告: {msg[:120]}")
                                            return
                except Exception:
                    pass

            page.on("response", _on_response)
        except Exception:
            pass

    def detect_rate_limit_warning(self, page: Page = None) -> str:
        """
        裏側HTTP 429検知フラグ、またはX画面上のトースト・アラート・ダイアログ内の
        レート制限・日次上限・送信不可・操作制限トークンを即時検知して理由文字列を返す。
        """
        if self.rate_limit_detected and self.rate_limit_reason:
            return self.rate_limit_reason

        target_page = page or self.page
        if target_page is None:
            return ""
        try:
            if target_page.is_closed():
                return ""
        except Exception:
            return ""

        rate_limit_tokens = [
            "1日の上限に達しました",
            "一日の上限に達しました",
            "本日の上限に達しました",
            "送信上限に達しました",
            "メッセージの上限に達しました",
            "ダイレクトメッセージの送信上限",
            "フォローの上限に達しました",
            "いいねの上限に達しました",
            "操作が制限されています",
            "一時的に機能が制限されています",
            "機能が制限されています",
            "アカウントが制限されています",
            "一部の機能が制限されています",
            "送信できませんでした",
            "ポストを送信できませんでした",
            "返信できませんでした",
            "自動化されたリクエスト",
            "自動的に行われた可能性",
            "しばらく待ってからもう一度お試しください",
            "数分待ってからやり直してください",
            "Limit reached",
            "daily limit",
            "rate limit",
            "limit for sending",
            "unable to follow more people",
            "This request looks like it might be automated",
            "Your account may not be allowed to perform this action",
            "You have reached your daily limit",
            "Message failed to send",
        ]
        # UIアラート・トースト・ダイアログ領域のみを優先走査（通常タイムライン本文の誤検知防止）
        ui_selectors = (
            '[data-testid="toast"]',
            '[role="alert"]',
            'div[role="dialog"]',
            'div[aria-modal="true"]',
            '[data-testid="sheetDialog"]',
            '[data-testid="confirmationSheetDialog"]',
            '[data-testid="error-detail"]',
            '[data-testid="emptyState"]',
        )
        for sel in ui_selectors:
            try:
                loc = target_page.locator(sel)
                cnt = min(loc.count(), 4)
                for idx in range(cnt):
                    el = loc.nth(idx)
                    try:
                        if not el.is_visible():
                            continue
                        txt = (el.inner_text() or "").strip()
                    except Exception:
                        continue
                    if not txt:
                        continue
                    # 対象アカウント側のDM閉鎖ダイアログはレート制限ではないため除外
                    if any(ex in txt for ex in ("受信トレイは閉じられています", "受信トレイが閉じられています", "相手のXナンバー", "認証済みユーザーのみ")):
                        continue
                    txt_l = txt.lower()
                    for tok in rate_limit_tokens:
                        if tok.lower() in txt_l:
                            snippet = re.sub(r'\s+', ' ', txt).strip()[:120]
                            reason = f"画面警告検知「{tok}」({snippet})"
                            self._record_rate_limit(reason)
                            return self.rate_limit_reason
            except Exception:
                continue

        return self.rate_limit_reason if self.rate_limit_detected else ""

    def get_screenshot_dir(self) -> str:
        """スクショフォルダのパスを取得し、無ければ自動作成"""
        base = self.base_dir or os.path.dirname(os.path.abspath(__file__))
        for folder_name in ["スクショフォルダ", "screenshots", "screenshot", "error_screenshots"]:
            p = os.path.join(base, folder_name)
            if os.path.isdir(p):
                return p
        default_p = os.path.join(base, "スクショフォルダ")
        os.makedirs(default_p, exist_ok=True)
        return default_p

    def capture_error_screenshot(self, label: str = "error", account_id: str = "", target_id: str = "") -> str:
        """エラー発生時のブラウザ画面を スクショフォルダ へPNG保存"""
        try:
            ss_dir = self.get_screenshot_dir()
            acc = normalize_screen_name(account_id or self.current_account_id or "") or "account"
            tgt = normalize_screen_name(target_id or "")
            safe_acc = re.sub(r'[\\/*?:"<>|\s]+', '_', acc).strip('_') or "account"
            safe_lbl = re.sub(r'[\\/*?:"<>|\s]+', '_', str(label or "error")).strip('_') or "error"
            safe_tgt = re.sub(r'[\\/*?:"<>|\s]+', '_', tgt).strip('_') if tgt else ""
            ts = time.strftime("%Y%m%d_%H%M%S")
            parts = [ts, safe_acc, safe_lbl]
            if safe_tgt:
                parts.append(safe_tgt)
            fname = "_".join(parts)[:140] + ".png"
            save_path = os.path.join(ss_dir, fname)

            target_page = self.page
            if target_page is None or target_page.is_closed():
                target_page = None
                if self.context is not None:
                    for p in reversed(self.context.pages):
                        try:
                            if not p.is_closed():
                                target_page = p
                                break
                        except Exception:
                            pass
            if target_page is None:
                return ""

            target_page.screenshot(path=save_path, timeout=5000)
            self.last_error_screenshot = save_path
            print(f"   📸 [エラースクショ保存] {os.path.join('スクショフォルダ', fname)}", flush=True)
            return save_path
        except Exception as ss_err:
            print(f"   ⚠️ [スクショ保存失敗] {ss_err}", flush=True)
            return ""

    def _cleanup_profile_locks(self):
        """プロファイルフォルダ内の残存ロックファイルをクリーンアップ (Windows lock/EBUSY対策)"""
        if not self.user_data_dir or not os.path.isdir(self.user_data_dir):
            return
        lock_names = ["SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile"]
        for name in lock_names:
            p = os.path.join(self.user_data_dir, name)
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

    def _terminate_zombie_browsers(self):
        """同一プロファイルを掴んだままバックグラウンドで死んでいるchrome/msedgeゾンビプロセスを解放"""
        if sys.platform != "win32" or not self.user_data_dir:
            return
        prof_name = os.path.basename(os.path.normpath(self.user_data_dir))
        if not prof_name or prof_name in ["", ".", ".."]:
            return
        try:
            # 該当プロファイルフォルダ名を含むプロセスのみピンポイントで解放（ユーザー自身の個人ブラウザには一切干渉しない）
            ps_cmd = f'Get-CimInstance Win32_Process -Filter "Name=\'chrome.exe\' OR Name=\'msedge.exe\'" | Where-Object {{ $_.CommandLine -like \'*{prof_name}*\' }} | ForEach-Object {{ Stop-Process -Id $_.ProcessId -Force }}'
            cflags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd], capture_output=True, timeout=3, creationflags=cflags)
        except Exception:
            pass

    def _get_launch_candidates(self) -> list:
        """
        起動候補ブラウザを優先度順に決定:
        Windows Defenderなどのセキュリティソフトが AppData 以下の ms-playwright/chrome.exe を
        「spawn UNKNOWN」でブロックすることがあるため、
        PCにインストール済みの正規署名ブラウザ (Google Chrome / Microsoft Edge) を最優先し、
        万一失敗した場合でも自動でフォールバックして確実にウィンドウを開く。
        """
        candidates = []
        if self.preferred_channel:
            pref = self.preferred_channel.strip().lower()
            if pref in ["chrome", "google-chrome", "googlechrome"]:
                candidates.append("chrome")
            elif pref in ["edge", "msedge"]:
                candidates.append("msedge")
            elif pref in ["chromium", "playwright"]:
                candidates.append(None)
            else:
                candidates.append(pref)

        # 1. Google Chrome (PCにインストールされている場合、最も安定・高速・BAN耐性高)
        chrome_paths = [
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.expandvars(r"%LocalAppData%\Google\Chrome\Application\chrome.exe"),
            os.path.expandvars(r"%ProgramFiles%\Google\Chrome\Application\chrome.exe"),
            os.path.expandvars(r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"),
        ]
        if any(os.path.isfile(p) for p in chrome_paths):
            if "chrome" not in candidates:
                candidates.append("chrome")

        # 2. Microsoft Edge (Windows 10/11標準搭載。Microsoft署名済みでセキュリティソフトに絶対ブロックされない)
        edge_paths = [
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            os.path.expandvars(r"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"),
            os.path.expandvars(r"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"),
        ]
        if any(os.path.isfile(p) for p in edge_paths):
            if "msedge" not in candidates:
                candidates.append("msedge")

        # 3. 常に Chrome と Edge を候補に保持 (Playwrightがレジストリ等から検知できるため)
        if "chrome" not in candidates:
            candidates.append("chrome")
        if "msedge" not in candidates:
            candidates.append("msedge")

        # 4. Playwright 同梱 Chromium (最後尾)
        if None not in candidates:
            candidates.append(None)

        return candidates

    def start(self, user_data_dir: str = ""):
        """ブラウザを単一タブモードで起動（アカウント別の永続Cookie/IndexedDB暗号化鍵キャッシュ対応）"""
        self._closing = False
        if user_data_dir:
            self.user_data_dir = user_data_dir
        if not self.playwright:
            self.playwright = sync_playwright().start()
        
        args = [
            "--disable-blink-features=AutomationControlled",
            "--no-default-browser-check",
            "--no-first-run",
            "--hide-crash-restore-bubble",
            "--disable-session-crashed-bubble",
            "--disable-infobars",
        ]
        if not self.headless:
            args.append("--start-maximized")
        if self.stealth_mode:
            args.append("--force-webrtc-ip-handling-policy=disable_non_proxied_udp")
        if self.low_spec_mode:
            args.extend([
                "--disable-gpu",
                "--disable-dev-shm-usage",
                "--disable-background-networking",
                "--disable-extensions",
                "--disable-sync",
                "--metrics-recording-only",
                "--mute-audio",
                "--no-first-run",
                "--renderer-process-limit=2",
            ])

        launch_candidates = self._get_launch_candidates()
        self.context = None
        self.browser = None
        self.page = None
        last_error = None
        eff_viewport = _get_account_viewport(self.user_data_dir, self.current_account_id, stealth_enabled=self.stealth_mode)

        if self.user_data_dir:
            os.makedirs(self.user_data_dir, exist_ok=True)
            lock_ok, lock_msg = acquire_profile_session_lock(
                self.user_data_dir,
                account_id=self.current_account_id,
                guard_enabled=self.simultaneous_guard,
            )
            if not lock_ok:
                raise RuntimeError(f"SIMULTANEOUS_GUARD_BLOCKED:{lock_msg}")
            self._terminate_zombie_browsers()
            self._cleanup_profile_locks()
            sanitize_chrome_profile_exit_state(self.user_data_dir)
            rebind_prepared, rebind_reason = prepare_profile_rebind_if_needed(self.user_data_dir)
            if self.auto_cache_cleanup:
                freed_b, freed_cnt = cleanup_profile_cache(self.user_data_dir)
                if freed_b >= 1024 * 1024:
                    print(f"   🧹 [起動前キャッシュ掃除] {freed_b / (1024 * 1024):.1f} MB ({freed_cnt}ファイル) を削除しました（Cookie保持）", flush=True)

            for ch in launch_candidates:
                ch_label = "Google Chrome (channel='chrome')" if ch == "chrome" else (
                    "Microsoft Edge (channel='msedge')" if ch == "msedge" else "Playwright同梱 Chromium"
                )
                try:
                    self._cleanup_profile_locks()
                    sanitize_chrome_profile_exit_state(self.user_data_dir)
                    launch_kwargs = {
                        "user_data_dir": self.user_data_dir,
                        "headless": self.headless,
                        "args": args,
                        "ignore_default_args": ["--enable-automation"],
                        "locale": "ja-JP",
                    }
                    if self.headless:
                        launch_kwargs["viewport"] = eff_viewport
                    else:
                        launch_kwargs["no_viewport"] = True
                    if self.stealth_mode:
                        launch_kwargs["timezone_id"] = "Asia/Tokyo"
                    if ch:
                        launch_kwargs["channel"] = ch
                    else:
                        launch_kwargs["user_agent"] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36"
                    if self.stealth_mode and self.headless and "user_agent" not in launch_kwargs:
                        launch_kwargs["user_agent"] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36"
                    
                    print(f"🌐 ブラウザ [{ch_label}] を起動試行中... ({'画面非表示' if self.headless else '画面表示'} / {eff_viewport['width']}x{eff_viewport['height']})", flush=True)
                    self.context = self.playwright.chromium.launch_persistent_context(**launch_kwargs)
                    self.active_channel = ch
                    print(f"✅ ブラウザ [{ch_label}] の起動に成功しました！（{'ヘッドレス起動' if self.headless else 'ウィンドウ表示'}）", flush=True)
                    break
                except Exception as e:
                    last_error = e
                    err_brief = str(e).splitlines()[0] if str(e) else "unknown"
                    print(f"   ⚠️ [{ch_label}] 起動スキップ: {err_brief[:100]}。次の候補ブラウザへ自動切替...", flush=True)
                    try:
                        if self.playwright is None:
                            self.playwright = sync_playwright().start()
                    except Exception:
                        pass
                    continue

            if self.context is None:
                raise RuntimeError(
                    f"すべてのブラウザ候補で起動に失敗しました (最後のエラー: {last_error})。\n"
                    "【原因と対策】\n"
                    "1. Windows Defender等のセキュリティソフトが AppData 実行をブロックした可能性があります。\n"
                    "2. PCにGoogle Chrome または Microsoft Edge があることを確認してください。\n"
                    "3. ツール付属の『【修復】ブラウザ起動エラー解消.bat』を実行してブラウザ環境を修復してください。"
                )

            # ポータブルセッション (portable_session.json) / storage_state.json からの復元判定:
            # 1) .portable_needs_rebind が存在するとき（別PC/VPS移行・ZIP取り込み直後）は最優先で全Cookie + localStorage を復元
            # 2) 手動Chromeログインで生成された正規の Cookies SQLite DB が新しい場合は上書きしない
            portable_file = os.path.join(self.user_data_dir, PORTABLE_SESSION_FILENAME)
            state_file = os.path.join(self.user_data_dir, "storage_state.json")
            rebind_flag_file = os.path.join(self.user_data_dir, PORTABLE_REBIND_FLAG)
            rebind_active = rebind_prepared or os.path.exists(rebind_flag_file)

            cookie_db_candidates = [
                os.path.join(self.user_data_dir, "Default", "Network", "Cookies"),
                os.path.join(self.user_data_dir, "Default", "Cookies"),
            ]
            cookie_mtimes = [os.path.getmtime(cp) for cp in cookie_db_candidates if os.path.isfile(cp) and os.path.getsize(cp) > 0]

            restore_source = ""
            for cand in (portable_file, state_file):
                if os.path.isfile(cand) and os.path.getsize(cand) > 10:
                    if rebind_active or (not cookie_mtimes) or (os.path.getmtime(cand) > max(cookie_mtimes)):
                        restore_source = cand
                        break

            if restore_source:
                self._restore_portable_session_to_context(restore_source, is_rebind=rebind_active)
            elif not os.path.isfile(os.path.join(self.user_data_dir, HOST_FINGERPRINT_FILENAME)):
                save_host_fingerprint(self.user_data_dir)

            self.browser = None
            if len(self.context.pages) > 0:
                self.page = self.context.pages[0]
            else:
                self.page = self.context.new_page()
        else:
            for ch in launch_candidates:
                ch_label = "Google Chrome (channel='chrome')" if ch == "chrome" else (
                    "Microsoft Edge (channel='msedge')" if ch == "msedge" else "Playwright同梱 Chromium"
                )
                try:
                    launch_kwargs = {
                        "headless": self.headless,
                        "args": args,
                        "ignore_default_args": ["--enable-automation"],
                    }
                    if ch:
                        launch_kwargs["channel"] = ch
                    self.browser = self.playwright.chromium.launch(**launch_kwargs)
                    self.active_channel = ch
                    break
                except Exception as e:
                    last_error = e
                    continue

            if self.browser is None:
                raise RuntimeError(f"ブラウザの起動に失敗しました: {last_error}")

            ctx_kwargs = {
                "locale": "ja-JP",
            }
            if self.headless:
                ctx_kwargs["viewport"] = eff_viewport
            else:
                ctx_kwargs["no_viewport"] = True
            if self.stealth_mode:
                ctx_kwargs["timezone_id"] = "Asia/Tokyo"
            if not self.active_channel or (self.stealth_mode and self.headless):
                ctx_kwargs["user_agent"] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/134.0.0.0 Safari/537.36"
            self.context = self.browser.new_context(**ctx_kwargs)
            self.page = self.context.new_page()

        # 1.5 ステルス補強 init_script 登録 (項目5)
        if self.stealth_mode and self.context:
            try:
                stealth_js = build_stealth_init_script(True)
                if stealth_js:
                    self.context.add_init_script(stealth_js)
            except Exception:
                pass

        # 2. メインページ生成完了後にのみ、別タブ・ポップアップ抑止リスナー＆レート制限検知リスナーを登録
        self.context.on("page", self._on_new_page)
        self._attach_safety_listeners(self.page)
        self.activate_window(force=True)

        # ★ 通信軽量化・ブロック方式 (2=安全軽量 / 1=全遮断 / 0=通常読込)
        eff_bm_mode = getattr(self, "block_media_mode", "2" if self.block_media else "0")
        if eff_bm_mode in ("1", "2"):
            def _block_media_route(route):
                if getattr(self, "_closing", False):
                    try:
                        return route.abort()
                    except Exception:
                        return
                try:
                    req = route.request
                    res_type = (req.resource_type or "").lower()
                    url_lower = (req.url or "").lower()
                    url_path = url_lower.split("?")[0].split("#")[0]

                    # API / GraphQL / JSON 通信は常に通過
                    if any(k in url_lower for k in ["/i/api/", "/api/", ".json", "graphql"]):
                        return route.continue_()

                    if eff_bm_mode == "1":
                        # 1=全遮断: 画像・動画・フォント・全メディアCDNをすべて遮断
                        if res_type in ("image", "media", "font", "imageset"):
                            return route.abort()

                        all_media_exts = (
                            ".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".ico", ".svg", ".avif",
                            ".mp4", ".m3u8", ".m4s", ".ts", ".webm", ".mov", ".avi",
                            ".woff", ".woff2", ".ttf", ".otf", ".eot",
                        )
                        if any(url_path.endswith(ext) or (ext + "?") in url_lower or (ext + "&") in url_lower for ext in all_media_exts):
                            return route.abort()

                        all_media_domains = (
                            "video.twimg.com",
                            "pbs.twimg.com/media",
                            "pbs.twimg.com/tweet_video",
                            "pbs.twimg.com/amplify_video",
                            "pbs.twimg.com/ext_tw_video",
                            "pbs.twimg.com/card_img",
                            "ton.twitter.com",
                        )
                        if any(dom in url_lower for dom in all_media_domains):
                            return route.abort()

                        return route.continue_()

                    # 2=安全軽量（推奨）: WebフォントやUIアイコン(abs.twimg.com/SVG/ICO/フォント)は通常読込し、
                    # タイムラインの投稿画像・動画・カード画像・重メディアのみを遮断
                    font_exts = (".woff", ".woff2", ".ttf", ".otf", ".eot")
                    ui_icon_exts = (".svg", ".ico")
                    if res_type == "font" or any(url_path.endswith(ext) for ext in font_exts):
                        return route.continue_()
                    if "abs.twimg.com" in url_lower or any(url_path.endswith(ext) for ext in ui_icon_exts):
                        return route.continue_()
                    if any(safe_p in url_lower for safe_p in ("/emoji/", "twemoji", "/favicon", "/icons/", "pbs.twimg.com/profile_images", "pbs.twimg.com/sticky/")):
                        return route.continue_()

                    if res_type == "media":
                        return route.abort()

                    timeline_media_domains = (
                        "video.twimg.com",
                        "pbs.twimg.com/media",
                        "pbs.twimg.com/tweet_video",
                        "pbs.twimg.com/amplify_video",
                        "pbs.twimg.com/ext_tw_video",
                        "pbs.twimg.com/card_img",
                        "pbs.twimg.com/ext_tw_video_thumb",
                        "pbs.twimg.com/amplify_video_thumb",
                    )
                    if any(dom in url_lower for dom in timeline_media_domains):
                        return route.abort()

                    video_exts = (".mp4", ".m3u8", ".m4s", ".ts", ".webm", ".mov", ".avi")
                    if any(url_path.endswith(ext) or (ext + "?") in url_lower for ext in video_exts):
                        return route.abort()

                    timeline_img_exts = (".jpg", ".jpeg", ".png", ".gif", ".webp", ".bmp", ".avif")
                    if res_type in ("image", "imageset") or any(url_path.endswith(ext) or (ext + "?") in url_lower for ext in timeline_img_exts):
                        return route.abort()

                    return route.continue_()
                except Exception:
                    if getattr(self, "_closing", False):
                        return
                    try:
                        return route.continue_()
                    except Exception:
                        pass

            try:
                self.context.route("**/*", _block_media_route)
            except Exception:
                pass

    def _restore_portable_session_to_context(self, session_file: str, is_rebind: bool = False) -> bool:
        """portable_session.json (または storage_state.json) から全Cookie と localStorage(origins) を復元する"""
        if not self.context or not session_file or not os.path.isfile(session_file):
            return False
        try:
            with open(session_file, "r", encoding="utf-8") as f:
                state_data = json.load(f)
            if not isinstance(state_data, dict):
                return False

            raw_cookies = state_data.get("cookies", []) or []
            sanitized = [sc for sc in (_sanitize_playwright_cookie(c) for c in raw_cookies) if sc is not None]
            restored_cookie_cnt = 0
            if sanitized:
                try:
                    self.context.add_cookies(sanitized)
                    restored_cookie_cnt = len(sanitized)
                except Exception:
                    for sc in sanitized:
                        try:
                            self.context.add_cookies([sc])
                            restored_cookie_cnt += 1
                        except Exception:
                            pass

            origins_list = state_data.get("origins", []) or []
            origins_map = {}
            for item in origins_list:
                if not isinstance(item, dict):
                    continue
                origin_url = str(item.get("origin") or "").strip().rstrip("/")
                ls_items = item.get("localStorage", []) or []
                if origin_url and isinstance(ls_items, list) and ls_items:
                    kv = {}
                    for entry in ls_items:
                        if isinstance(entry, dict) and entry.get("name") is not None:
                            kv[str(entry.get("name"))] = "" if entry.get("value") is None else str(entry.get("value"))
                    if kv:
                        origins_map[origin_url] = kv

            if origins_map:
                origins_json = json.dumps(origins_map, ensure_ascii=False)
                # 対象originに最初に着地した時だけ localStorage を復元 (再バインド時は既存未設定キー/初回適用を確実に復元)
                init_js = f"""
                (() => {{
                    try {{
                        const originMap = {origins_json};
                        const curOrigin = (window.location && window.location.origin) ? window.location.origin.replace(/\\/+$/, '') : '';
                        if (!curOrigin || !originMap[curOrigin]) return;
                        const appliedKey = '__portable_ls_applied_' + curOrigin;
                        if (window.sessionStorage && window.sessionStorage.getItem(appliedKey) === '1') return;
                        const entries = originMap[curOrigin];
                        for (const [k, v] of Object.entries(entries)) {{
                            try {{
                                if ({"true" if is_rebind else "window.localStorage.getItem(k) === null"}) {{
                                    window.localStorage.setItem(k, v);
                                }}
                            }} catch (_e) {{}}
                        }}
                        if (window.sessionStorage) window.sessionStorage.setItem(appliedKey, '1');
                    }} catch (_err) {{}}
                }})();
                """
                try:
                    self.context.add_init_script(init_js)
                except Exception:
                    pass

            if is_rebind or restored_cookie_cnt > 0:
                fname = os.path.basename(session_file)
                print(
                    f"🔑 [セッション復元] {fname} から Cookie {restored_cookie_cnt}件 / localStorage {len(origins_map)}サイト を復元しました"
                    + ("（新環境へ再暗号化待機中）" if is_rebind else ""),
                    flush=True,
                )
            return restored_cookie_cnt > 0 or len(origins_map) > 0
        except Exception as e:
            print(f"⚠️ セッション復元エラー: {e}", flush=True)
            return False

    def is_safe_to_save_portable_session(self, page: Page = None, cookies: list = None) -> tuple[bool, str]:
        """現在のブラウザ状態がポータブルセッション保存に適した『正常ログイン状態』か判定"""
        target_page = page or self.page
        if target_page is None:
            return False, "ページ未初期化"
        try:
            if target_page.is_closed():
                return False, "ページが既に閉じられています"
        except Exception:
            return False, "ページ状態確認不可"

        try:
            cur_url = target_page.url or ""
        except Exception:
            cur_url = ""

        has_login_btn = False
        has_logged_in_dom = False
        has_challenge_ui = False
        body_text = ""

        try:
            has_login_btn = target_page.locator('a[data-testid="loginButton"], a[href="/login"]').count() > 0
        except Exception:
            pass
        try:
            has_logged_in_dom = (
                target_page.locator(
                    'a[data-testid="AppTabBar_DirectMessage_Link"], '
                    'div[data-testid="SideNav_AccountSwitcher_Button"], '
                    'button[data-testid="SideNav_NewTweet_Button"], '
                    'nav[aria-label="主要メニュー"], '
                    'nav[aria-label="Primary"]'
                ).count() > 0
            )
        except Exception:
            pass
        try:
            has_challenge_ui = target_page.locator('input[data-testid="ocfEnterTextTextInput"], [data-testid="ocfSettingsList"]').count() > 0
        except Exception:
            pass
        if not has_logged_in_dom:
            try:
                body_text = (target_page.locator("body").inner_text(timeout=1000) or "")[:800]
            except Exception:
                body_text = ""

        if cookies is None and self.context:
            try:
                cookies = self.context.cookies()
            except Exception:
                cookies = []

        return _evaluate_portable_session_safety(
            url=cur_url,
            cookies=cookies or [],
            has_login_btn=has_login_btn,
            has_logged_in_dom=has_logged_in_dom,
            has_challenge_ui=has_challenge_ui,
            body_text=body_text,
        )

    def save_portable_session(self, clear_rebind_flag: bool = False) -> bool:
        """
        認証Cookie・端末識別Cookie・localStorage(origins) を portable_session.json に安全保存。
        未ログイン/ログアウト/電話・SMS認証/ロック画面時は既存データを保護して上書きしない。
        """
        if not self.context or not self.user_data_dir:
            return False
        try:
            state = self.context.storage_state()
            if not isinstance(state, dict):
                return False
            cookies = state.get("cookies", []) or []
            origins = state.get("origins", []) or []

            is_safe, reason = self.is_safe_to_save_portable_session(self.page, cookies=cookies)
            portable_path = os.path.join(self.user_data_dir, PORTABLE_SESSION_FILENAME)
            if not is_safe:
                if os.path.isfile(portable_path) and not getattr(self, "_warned_portable_guard", False):
                    self._warned_portable_guard = True
                    print(f"🛡️ [ポータブルセッション保護] {reason} のため既存の {PORTABLE_SESSION_FILENAME} を上書きせず保護しました。", flush=True)
                return False

            self._warned_portable_guard = False
            os.makedirs(self.user_data_dir, exist_ok=True)
            payload = {
                "format_version": 1,
                "saved_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
                "account_id": getattr(self, "current_account_id", "") or "",
                "cookies": cookies,
                "origins": origins,
            }
            tmp_portable = portable_path + ".tmp"
            with open(tmp_portable, "w", encoding="utf-8") as f:
                json.dump(payload, f, ensure_ascii=False, indent=2)
            os.replace(tmp_portable, portable_path)

            state_file = os.path.join(self.user_data_dir, "storage_state.json")
            tmp_state = state_file + ".tmp"
            with open(tmp_state, "w", encoding="utf-8") as f:
                json.dump(state, f, ensure_ascii=False, indent=2)
            os.replace(tmp_state, state_file)

            save_host_fingerprint(self.user_data_dir)

            if clear_rebind_flag:
                rebind_flag = os.path.join(self.user_data_dir, PORTABLE_REBIND_FLAG)
                if os.path.exists(rebind_flag):
                    try:
                        os.remove(rebind_flag)
                        print("✅ [DPAPI再バインド完了] 新しいPC/VPS環境へのセッション再暗号化・再保存が完了しました。", flush=True)
                    except Exception:
                        pass
            return True
        except Exception:
            return False

    def save_storage_state(self, clear_rebind_flag: bool = False):
        """ブラウザのログインセッション・Cookie・localStorageを安全に永続保存"""
        self.save_portable_session(clear_rebind_flag=clear_rebind_flag)

    def _get_scroll_metrics(self, page: Page) -> dict:
        """現在のページ位置・スクロール可能高さ・表示ツイート数を安全に取得"""
        try:
            metrics = page.evaluate("""() => {
                const doc = document.scrollingElement || document.documentElement || document.body;
                const sh = doc ? Math.round(doc.scrollHeight || 0) : 0;
                const ch = Math.round(window.innerHeight || (doc ? doc.clientHeight : 0) || 0);
                const sy = Math.round(window.scrollY || (doc ? doc.scrollTop : 0) || 0);
                const tweets = document.querySelectorAll('article[data-testid="tweet"], div[data-testid="cellInnerDiv"]').length;
                let colBox = null;
                const col = document.querySelector('div[data-testid="primaryColumn"]') || document.querySelector('main[role="main"]');
                if (col) {
                    const r = col.getBoundingClientRect();
                    if (r && r.width > 120 && r.height > 120) {
                        colBox = { left: r.left, top: r.top, width: r.width, height: r.height };
                    }
                }
                return { scrollHeight: sh, innerHeight: ch, scrollY: sy, tweets: tweets, colBox: colBox };
            }""")
            if isinstance(metrics, dict):
                return metrics
        except Exception:
            pass
        return {"scrollHeight": 0, "innerHeight": 900, "scrollY": 0, "tweets": 0, "colBox": None}

    def _wait_for_timeline_scrollable(self, page: Page, max_wait_sec: float = 8.0, stop_checker=None, pause_checker=None) -> dict:
        """Xホーム/検索等のタイムライン描画とスクロール可能高さの確定を待つ"""
        deadline = time.time() + max(1.0, float(max_wait_sec or 8.0))
        metrics = self._get_scroll_metrics(page)
        while time.time() < deadline:
            if stop_checker:
                stop_checker()
            if pause_checker:
                pause_checker()
            if page.is_closed():
                break
            metrics = self._get_scroll_metrics(page)
            sh = int(metrics.get("scrollHeight") or 0)
            ch = int(metrics.get("innerHeight") or 0)
            tw = int(metrics.get("tweets") or 0)
            if (tw >= 2 and sh > ch + 120) or (sh > ch + 350):
                break
            time.sleep(0.4)
        return metrics

    def _scroll_timeline_step(self, page: Page, delta_y: int) -> tuple[int, int]:
        """
        人間らしいベジェ移動＋マウスホイールでタイムラインをスクロールし、
        scrollYが動かなかった場合はJS smooth scrollBy / PageDownへ確実フォールバックする。
        戻り値: (before_y, after_y)
        """
        metrics = self._get_scroll_metrics(page)
        before_y = int(metrics.get("scrollY") or 0)
        vp = page.viewport_size or {"width": 1280, "height": 900}
        vp_w = max(320, int(vp.get("width") or 1280))
        vp_h = max(320, int(vp.get("height") or 900))
        col_box = metrics.get("colBox")

        if isinstance(col_box, dict) and float(col_box.get("width") or 0) > 120:
            x_min = max(40, int(float(col_box["left"]) + float(col_box["width"]) * 0.2))
            x_max = min(vp_w - 40, int(float(col_box["left"]) + float(col_box["width"]) * 0.8))
            y_min = max(80, int(vp_h * 0.28))
            y_max = min(vp_h - 80, int(vp_h * 0.68))
        else:
            x_min, x_max = int(vp_w * 0.3), int(vp_w * 0.65)
            y_min, y_max = int(vp_h * 0.28), int(vp_h * 0.68)

        if x_max <= x_min:
            x_min, x_max = max(20, vp_w // 3), max(40, (vp_w * 2) // 3)
        if y_max <= y_min:
            y_min, y_max = max(40, vp_h // 3), max(60, (vp_h * 2) // 3)

        tx = random.randint(x_min, x_max)
        ty = random.randint(y_min, y_max)
        try:
            self._move_mouse_bezier(page, tx, ty)
        except Exception:
            pass

        try:
            ticks = random.randint(2, 4)
            step_y = delta_y / float(ticks)
            for t_i in range(ticks):
                cur_step = delta_y - int(round(step_y)) * (ticks - 1) if t_i == ticks - 1 else int(round(step_y))
                if cur_step != 0:
                    page.mouse.wheel(0, cur_step)
                time.sleep(random.uniform(0.05, 0.11))
            time.sleep(0.25)
        except Exception:
            pass

        after_metrics = self._get_scroll_metrics(page)
        after_y = int(after_metrics.get("scrollY") or 0)
        moved_ok = (after_y > before_y + 10) if delta_y > 0 else (after_y < before_y - 10)

        if not moved_ok:
            try:
                page.evaluate(
                    """(dy) => {
                        const doc = document.scrollingElement || document.documentElement || document.body;
                        if (doc && typeof doc.scrollBy === 'function') {
                            doc.scrollBy({ top: dy, behavior: 'smooth' });
                        }
                        if (typeof window.scrollBy === 'function') {
                            window.scrollBy({ top: dy, behavior: 'smooth' });
                        }
                    }""",
                    int(delta_y),
                )
                time.sleep(0.45)
                after_metrics = self._get_scroll_metrics(page)
                after_y = int(after_metrics.get("scrollY") or 0)
                moved_ok = (after_y > before_y + 10) if delta_y > 0 else (after_y < before_y - 10)
            except Exception:
                pass

        if not moved_ok:
            try:
                page.mouse.click(tx, ty)
                time.sleep(0.08)
                page.keyboard.press("PageDown" if delta_y > 0 else "PageUp")
                time.sleep(0.35)
                after_metrics = self._get_scroll_metrics(page)
                after_y = int(after_metrics.get("scrollY") or 0)
            except Exception:
                pass

        return before_y, after_y

    def perform_startup_warmup(self, warmup_mode: str = "always", account_id: str = "", stop_checker=None, logger=None) -> bool:
        """
        アカウント起動時の慣らし運転（ウォームアップ）:
        - ZIP取り込み/別PC環境変化直後 (.portable_needs_warmup あり): 10〜16秒かけてホームタイムラインを自然に閲覧・スクロールし、セッションを再保存してフラグ解除
        - 通常起動時 (warmup_mode == "always" または "startup_only"): タイムライン読込完了後にホームタイムラインを閲覧・スクロールして人間らしい挙動を付与
        - warmup_mode == "wait_only": 移行直後のみ起動時に実行（通常起動時は待機中ウォームアップのみ実施）
        - warmup_mode == "off": 実行せずスキップ
        """
        def _log(msg: str):
            if logger:
                try:
                    logger(msg)
                    return
                except Exception:
                    pass
            print(msg, flush=True)

        raw_mode = str(warmup_mode or "always").strip().lower()
        if raw_mode in ("0", "false", "no", "off", "無効"):
            mode = "off"
        elif raw_mode in ("1", "true", "yes", "on", "always", "毎回"):
            mode = "always"
        elif raw_mode in ("startup_only", "startup", "起動時のみ"):
            mode = "startup_only"
        elif raw_mode in ("wait_only", "wait", "待機中のみ"):
            mode = "wait_only"
        elif raw_mode in ("migration", "import", "rebind", "移行直後のみ"):
            mode = "migration"
        else:
            mode = "always"

        acc_label = normalize_screen_name(account_id or self.current_account_id or "") or "account"
        warmup_flag_path = os.path.join(self.user_data_dir, PORTABLE_WARMUP_FLAG) if self.user_data_dir else ""
        has_migration_flag = bool(warmup_flag_path and os.path.isfile(warmup_flag_path))

        if mode == "off" or (not has_migration_flag and mode not in ("always", "startup_only")):
            _log(f"ℹ️ [@{acc_label}] 起動時ウォームアップは現在OFF設定 (mode={mode}) のためスキップします。")
            return False

        page = self.ensure_page()
        if page is None or page.is_closed():
            return False
        self.activate_window()

        if has_migration_flag:
            scroll_rounds = random.randint(4, 5)
            step_min, step_max = 2.0, 3.4
            _log(f"☕ [@{acc_label}] 【移行後・起動時ウォームアップ】別PC/VPS移行直後のため、ホームタイムラインを自然に閲覧・慣らし運転します（約10〜15秒）...")
        else:
            scroll_rounds = random.randint(3, 4)
            step_min, step_max = 1.4, 2.5
            _log(f"☕ [@{acc_label}] 【起動時ウォームアップ】ホームタイムラインの描画完了を待って自然スクロール閲覧を行います...")

        try:
            cur_url = (page.url or "").lower()
            if "x.com/home" not in cur_url and "twitter.com/home" not in cur_url:
                page.goto("https://x.com/home", timeout=25000, wait_until="domcontentloaded")
                time.sleep(random.uniform(1.2, 2.0))

            # ログイン直後はXタイムラインのツイート描画がまだ完了していないため、スクロール可能になるまで確実に待機
            self._wait_for_timeline_scrollable(page, max_wait_sec=8.5, stop_checker=stop_checker)
            time.sleep(random.uniform(0.8, 1.4))

            actual_scroll_moves = 0
            max_scroll_y = 0
            for r_idx in range(scroll_rounds):
                if stop_checker:
                    stop_checker()
                if page.is_closed():
                    break

                if r_idx >= 2 and random.random() < 0.18:
                    delta_y = -random.randint(150, 280)
                else:
                    delta_y = random.randint(320, 620)

                before_y, after_y = self._scroll_timeline_step(page, delta_y)
                if after_y != before_y:
                    actual_scroll_moves += 1
                if after_y > max_scroll_y:
                    max_scroll_y = after_y

                pause = random.uniform(step_min, step_max)
                slept = 0.0
                while slept < pause:
                    if stop_checker:
                        stop_checker()
                    chunk = min(0.4, pause - slept)
                    time.sleep(chunk)
                    slept += chunk

            # ページ先頭付近へ自然に戻してからCookie・localStorageを更新保存
            try:
                page.evaluate("window.scrollTo({top: 0, behavior: 'smooth'})")
                time.sleep(random.uniform(0.8, 1.3))
            except Exception:
                pass

            self.save_portable_session(clear_rebind_flag=True)
            if has_migration_flag and warmup_flag_path and os.path.isfile(warmup_flag_path):
                try:
                    os.remove(warmup_flag_path)
                except Exception:
                    pass
            _log(f"   ✅ [@{acc_label}] 起動時ウォームアップ完了（スクロール実施: {actual_scroll_moves}/{scroll_rounds}回 / 最大到達Y={max_scroll_y}px・セッション最新化済み）")
            return True
        except Exception as e:
            _log(f"   ℹ️ [@{acc_label}] 起動時ウォームアップ終了: {e}")
            return False

    def perform_wait_warmup(
        self,
        deadline_ts: float,
        account_id: str = "",
        stop_checker=None,
        pause_checker=None,
        logger=None,
    ) -> bool:
        """
        ランダムインターバル等のターゲット間待機時間 (deadline_ts まで) を有効活用し、
        ホームタイムライン閲覧・人間らしいスクロール・閲覧小休止を行ってウォームアップする。
        ※ 追加の待ち時間は増やさず、本来の待機枠の中で完結する。
        """
        def _log(msg: str):
            if logger:
                try:
                    logger(msg)
                    return
                except Exception:
                    pass
            print(msg, flush=True)

        remaining = deadline_ts - time.time()
        if remaining < 8.0:
            return False

        page = self.ensure_page()
        if page is None or page.is_closed():
            return False

        acc_label = normalize_screen_name(account_id or self.current_account_id or "") or "account"
        _log(f"☕ [@{acc_label}] 【待機中ウォームアップ】残り約{remaining:.0f}秒のインターバル待機中、タイムライン閲覧・自然スクロールを行います...")

        def _sleep_until(target_ts: float):
            while time.time() < target_ts and time.time() < deadline_ts - 1.5:
                if stop_checker:
                    stop_checker()
                if pause_checker:
                    pause_checker()
                chunk = min(0.4, max(0.05, min(target_ts, deadline_ts - 1.5) - time.time()))
                if chunk > 0:
                    time.sleep(chunk)

        try:
            _sleep_until(time.time() + random.uniform(1.2, 2.2))
            if time.time() >= deadline_ts - 5.0:
                return False

            browse_url = "https://x.com/explore" if (remaining >= 45.0 and random.random() < 0.2) else "https://x.com/home"
            try:
                page.goto(browse_url, timeout=20000, wait_until="domcontentloaded")
            except Exception:
                pass
            wait_cap = max(1.5, min(6.5, (deadline_ts - 3.5) - time.time()))
            if wait_cap > 1.5:
                self._wait_for_timeline_scrollable(page, max_wait_sec=wait_cap, stop_checker=stop_checker, pause_checker=pause_checker)
            _sleep_until(time.time() + random.uniform(1.0, 2.0))

            scroll_cnt = 0
            while time.time() < deadline_ts - 3.0:
                if stop_checker:
                    stop_checker()
                if pause_checker:
                    pause_checker()
                if page.is_closed():
                    break

                if scroll_cnt >= 2 and random.random() < 0.15:
                    delta_y = -random.randint(150, 320)
                else:
                    delta_y = random.randint(280, 580)

                before_y, after_y = self._scroll_timeline_step(page, delta_y)
                if after_y != before_y:
                    scroll_cnt += 1

                dwell = random.uniform(6.0, 11.0) if random.random() < 0.25 else random.uniform(3.2, 6.8)
                _sleep_until(time.time() + dwell)

            if time.time() < deadline_ts - 1.0:
                try:
                    page.evaluate("window.scrollTo({top: 0, behavior: 'smooth'})")
                except Exception:
                    pass
                try:
                    self.save_portable_session(clear_rebind_flag=True)
                except Exception:
                    pass

            _log(f"   ✅ [@{acc_label}] 待機中ウォームアップ完了（スクロール{scroll_cnt}回・セッション保護保存済み）")
            return True
        except Exception as e:
            _log(f"   ℹ️ [@{acc_label}] 待機中ウォームアップ終了: {e}")
            return False

    @staticmethod
    def compute_human_reading_seconds(char_count: int, context_kind: str = "profile") -> float:
        """
        投稿・プロフィール文字数に応じた自然な「読む時間」(秒) を算出する。
        - 短い文字数 (0〜20文字): 1.6〜3.0秒
        - 通常〜長文 (21〜300文字+): 初見確認(1.3〜2.2秒) + 読解速度(14.5〜22.5文字/秒) で数秒〜最大15.5秒
        """
        chars = max(0, int(char_count or 0))
        if chars <= 20:
            sec = random.uniform(1.6, 3.0)
        else:
            speed_cps = random.uniform(14.5, 22.5)
            base_sec = random.uniform(1.3, 2.2)
            raw_sec = base_sec + (chars / speed_cps)
            if context_kind == "profile":
                raw_sec += random.uniform(0.3, 0.8)
            sec = min(15.5, max(2.2, raw_sec)) * random.uniform(0.92, 1.08)
        return round(min(16.0, max(1.5, sec)), 2)

    def _measure_visible_reading_chars(self, page, target_tweet=None, context_kind: str = "profile") -> dict:
        """画面に表示されている対象ポスト（前後文脈含む）およびプロフィールの文字数を取得する"""
        tweet_chars = 0
        bio_chars = 0
        posts_chars = 0
        if target_tweet is not None:
            try:
                t_txt = target_tweet.locator('div[data-testid="tweetText"]').all_inner_texts()
                tweet_chars += sum(len(str(t or "").strip()) for t in (t_txt or []))
            except Exception:
                pass
        if page is not None:
            try:
                res = page.evaluate(
                    """(ctxKind) => {
                        const cleanLen = (s) => String(s || '').replace(/\\s+/g, ' ').trim().length;
                        let bio = 0;
                        const bioEl = document.querySelector('[data-testid="UserDescription"]');
                        if (bioEl) bio = cleanLen(bioEl.innerText || bioEl.textContent || '');
                        const artTexts = Array.from(document.querySelectorAll('article[data-testid="tweet"] [data-testid="tweetText"]'))
                            .slice(0, 3)
                            .map(el => cleanLen(el.innerText || el.textContent || ''));
                        const posts = artTexts.reduce((a, b) => a + b, 0);
                        return { bio, posts };
                    }""",
                    str(context_kind or "profile"),
                )
                if isinstance(res, dict):
                    bio_chars = int(res.get("bio") or 0)
                    posts_chars = int(res.get("posts") or 0)
            except Exception:
                pass
        if context_kind == "tweet":
            total = max(tweet_chars, min(posts_chars, 420))
            if bio_chars > 0:
                total += min(bio_chars, 160)
        else:
            total = bio_chars + min(posts_chars, 360)
        return {
            "total_chars": max(0, int(total)),
            "bio_chars": bio_chars,
            "tweet_chars": max(tweet_chars, posts_chars),
        }

    def browse_profile_like_human(
        self,
        target_screen_name: str = "",
        context_kind: str = "profile",
        target_tweet=None,
        extra_chars: int = 0,
    ):
        """
        ターゲットのプロフ/ポスト画面を開いた直後に、即操作せず
        相手の投稿・プロフィール文字数に応じた「読む時間」(数秒〜十数秒) と自然なスクロール閲覧を行う。
        同一ターゲットへ連続して連動いいね/フォロー等を行う場合は重複長時間待機を回避する。
        """
        if not getattr(self, "organic_browsing_enabled", True):
            return
        if self.detect_rate_limit_warning():
            return
        try:
            page = self.page
            if page is None or page.is_closed():
                return

            clean_u = normalize_screen_name(target_screen_name).lower()
            now_ts = time.time()
            recent_map = getattr(self, "_recently_read_targets", None)
            if not isinstance(recent_map, dict):
                recent_map = {}
                self._recently_read_targets = recent_map

            # 直近75秒以内に同一ユーザーを十分に閲覧済みの場合は短い視線確認のみ
            prev_ts = recent_map.get(clean_u, 0.0) if clean_u else 0.0
            if clean_u and prev_ts > 0.0 and (now_ts - prev_ts) < 75.0:
                time.sleep(random.uniform(0.55, 1.25))
                if target_tweet is not None:
                    try:
                        target_tweet.scroll_into_view_if_needed(timeout=2500)
                    except Exception:
                        pass
                return

            measured = self._measure_visible_reading_chars(page, target_tweet=target_tweet, context_kind=context_kind)
            eff_chars = max(int(measured.get("total_chars") or 0), int(extra_chars or 0))
            read_sec = self.compute_human_reading_seconds(eff_chars, context_kind=context_kind)

            if eff_chars >= 20 or read_sec >= 2.5:
                who_lbl = f"@{clean_u}" if clean_u else ("対象ポスト" if context_kind == "tweet" else "プロフィール")
                print(
                    f"   👀 [閲覧・読込待機] {who_lbl} の本文/プロフ({eff_chars}文字)に応じて約 {read_sec:.1f}秒 閲覧してから操作します...",
                    flush=True,
                )

            p1 = read_sec * random.uniform(0.38, 0.52)
            time.sleep(p1)
            if self.detect_rate_limit_warning():
                return

            delta1 = random.randint(150, 320)
            try:
                page.mouse.wheel(0, delta1)
            except Exception:
                pass

            p2 = read_sec * random.uniform(0.30, 0.44)
            time.sleep(p2)
            if self.detect_rate_limit_warning():
                return

            if target_tweet is not None:
                try:
                    target_tweet.scroll_into_view_if_needed(timeout=2500)
                except Exception:
                    pass
            elif context_kind == "profile":
                try:
                    page.mouse.wheel(0, -random.randint(max(80, delta1 - 40), delta1 + 60))
                except Exception:
                    pass
            elif random.random() < 0.5:
                try:
                    page.mouse.wheel(0, -random.randint(90, 220))
                except Exception:
                    pass

            rem = max(0.0, read_sec - p1 - p2)
            if rem > 0.15:
                time.sleep(rem)

            if clean_u:
                recent_map[clean_u] = time.time()
                if len(recent_map) > 300:
                    cutoff = time.time() - 180.0
                    self._recently_read_targets = {k: v for k, v in recent_map.items() if v >= cutoff}
        except Exception:
            pass

    def perform_organic_detour(
        self,
        account_id: str = "",
        stop_checker=None,
        pause_checker=None,
        logger=None,
    ) -> bool:
        """
        数件おき（3〜5件ごと）に挟む非営業の人間らしい寄り道行動:
        - ホームタイムラインの自然閲覧＋スクロール
        - 通知タブ確認（/notifications）
        - ホーム上の一般ポストスレッドを数秒だけ閲覧して戻る（ランダムないいね・フォローは一切しない）
        """
        if not getattr(self, "organic_browsing_enabled", True):
            return False
        if self.detect_rate_limit_warning():
            return False

        def _log(msg: str):
            if logger:
                try:
                    logger(msg)
                    return
                except Exception:
                    pass
            print(msg, flush=True)

        page = self.ensure_page()
        if page is None or page.is_closed():
            return False
        self.activate_window()

        acc_label = normalize_screen_name(account_id or self.current_account_id or "") or "account"
        scenario = random.choice(["home_scroll", "notifications", "thread_peek"])
        scenario_jp = {
            "home_scroll": "ホームタイムライン閲覧",
            "notifications": "通知欄確認",
            "thread_peek": "通常タイムライン＋投稿スレッド閲覧",
        }.get(scenario, "自然閲覧")

        _log(f"🚶 [@{acc_label}] 【人間らしい寄り道行動】「{scenario_jp}」を実施して営業一直線パターンを緩和します...")

        def _guard_wait(sec: float):
            end_t = time.time() + max(0.2, float(sec))
            while time.time() < end_t:
                if stop_checker:
                    stop_checker()
                if pause_checker:
                    pause_checker()
                if self.detect_rate_limit_warning(page):
                    return False
                time.sleep(min(0.4, max(0.05, end_t - time.time())))
            return True

        try:
            if scenario == "notifications":
                try:
                    page.goto("https://x.com/notifications", timeout=22000, wait_until="domcontentloaded")
                except Exception:
                    pass
                if not _guard_wait(random.uniform(2.2, 3.6)):
                    return False
                self._scroll_timeline_step(page, random.randint(240, 460))
                if not _guard_wait(random.uniform(2.0, 3.8)):
                    return False
                self._scroll_timeline_step(page, -random.randint(120, 260))
                _guard_wait(random.uniform(1.0, 2.0))
            else:
                try:
                    page.goto("https://x.com/home", timeout=22000, wait_until="domcontentloaded")
                except Exception:
                    pass
                self._wait_for_timeline_scrollable(page, max_wait_sec=5.5, stop_checker=stop_checker, pause_checker=pause_checker)
                if self.detect_rate_limit_warning(page):
                    return False

                if scenario == "thread_peek":
                    self._scroll_timeline_step(page, random.randint(260, 520))
                    if not _guard_wait(random.uniform(1.5, 2.8)):
                        return False
                    picked_href = ""
                    try:
                        arts = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
                        if arts.count() == 0:
                            arts = page.locator('article[data-testid="tweet"]')
                        cand_hrefs = []
                        for idx in range(min(arts.count(), 10)):
                            art = arts.nth(idx)
                            try:
                                a_info = self._inspect_tweet_article(art)
                                if a_info.get("is_ad"):
                                    continue
                            except Exception:
                                pass
                            st_links = art.locator('a[href*="/status/"]')
                            for s_idx in range(min(st_links.count(), 4)):
                                h = (st_links.nth(s_idx).get_attribute("href") or "").split("?")[0]
                                if "/status/" in h and "/photo/" not in h and "/analytics" not in h:
                                    cand_hrefs.append(h)
                                    break
                        if cand_hrefs:
                            picked_href = random.choice(cand_hrefs[:6])
                    except Exception:
                        picked_href = ""
                    if picked_href:
                        dest = f"https://x.com{picked_href}" if picked_href.startswith("/") else picked_href
                        try:
                            page.goto(dest, timeout=20000, wait_until="domcontentloaded")
                        except Exception:
                            pass
                        if not _guard_wait(random.uniform(2.2, 3.8)):
                            return False
                        self._scroll_timeline_step(page, random.randint(240, 480))
                        _guard_wait(random.uniform(1.5, 2.8))
                else:
                    rounds = random.randint(2, 3)
                    for r_i in range(rounds):
                        delta_y = -random.randint(120, 260) if (r_i == rounds - 1 and random.random() < 0.3) else random.randint(280, 560)
                        self._scroll_timeline_step(page, delta_y)
                        if not _guard_wait(random.uniform(2.0, 3.8)):
                            return False

            _log(f"   ✅ [@{acc_label}] 寄り道行動完了（通常処理へ戻ります）")
            return True
        except Exception as d_err:
            _log(f"   ℹ️ [@{acc_label}] 寄り道行動スキップ/終了: {d_err}")
            return False

    def _on_new_page(self, new_page: Page):
        """別タブやポップアップが開こうとしたら閉じる（シャドウバン検査等の一時ヘルパータブは許可）"""
        try:
            if getattr(self, "_allow_helper_tab_count", 0) > 0 or new_page in getattr(self, "_helper_pages", set()):
                return
            # メインページが稼働中で、かつ新しく開いたページがメインページと異なる場合のみ閉じる
            if self.page is not None and new_page != self.page:
                try:
                    new_page.close()
                except Exception:
                    pass
        except Exception:
            pass

    def ensure_page(self) -> Page:
        """有効なメインページを取得（万一閉じられた、またはブラウザ終了中の場合は自動復旧・再起動）"""
        try:
            if self.context is None or self.playwright is None:
                self.start(self.user_data_dir)
            if self.page is None or self.page.is_closed():
                alive_pages = [p for p in self.context.pages if not p.is_closed()]
                if alive_pages:
                    self.page = alive_pages[0]
                else:
                    self.page = self.context.new_page()
            if self.page is not None:
                self._attach_safety_listeners(self.page)
        except Exception:
            try:
                self.start(self.user_data_dir)
            except Exception:
                pass
        return self.page

    def activate_window(self, force: bool = False) -> bool:
        """表示モードで稼働中のXブラウザウィンドウを最前面（アクティブ）かつ最大化にする"""
        if getattr(self, "headless", False):
            return False
        page = getattr(self, "page", None)
        if page is None:
            return False
        try:
            if page.is_closed():
                return False
        except Exception:
            return False
        now = time.time()
        if not force and (now - float(getattr(self, "_last_window_activate_ts", 0.0) or 0.0)) < 1.2:
            return True
        self._last_window_activate_ts = now
        try:
            try:
                if self.context is not None:
                    cdp = self.context.new_cdp_session(page)
                    win_info = cdp.send("Browser.getWindowForTarget")
                    win_id = win_info.get("windowId") if isinstance(win_info, dict) else None
                    bounds = win_info.get("bounds") if isinstance(win_info, dict) else None
                    if win_id is not None:
                        cur_state = bounds.get("windowState") if isinstance(bounds, dict) else ""
                        if cur_state == "minimized":
                            cdp.send("Browser.setWindowBounds", {"windowId": win_id, "bounds": {"windowState": "normal"}})
                            time.sleep(0.05)
                        if cur_state != "maximized":
                            cdp.send("Browser.setWindowBounds", {"windowId": win_id, "bounds": {"windowState": "maximized"}})
                    try:
                        cdp.detach()
                    except Exception:
                        pass
            except Exception:
                pass

            if sys.platform == "win32":
                try:
                    import ctypes
                    from ctypes import wintypes

                    user32 = ctypes.windll.user32
                    kernel32 = ctypes.windll.kernel32
                    try:
                        user32.AllowSetForegroundWindow(-1)
                    except Exception:
                        pass

                    try:
                        page_title = (page.title() or "").strip()
                    except Exception:
                        page_title = ""
                    title_key = page_title[:22].lower() if page_title else ""

                    matched_hwnds = []
                    fallback_hwnds = []
                    WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

                    def _enum_cb(hwnd, lparam):
                        try:
                            if not user32.IsWindowVisible(hwnd):
                                return True
                            if user32.GetWindow(hwnd, 4):  # GW_OWNER != 0 はサブウィンドウ
                                return True
                            cls_buf = ctypes.create_unicode_buffer(128)
                            user32.GetClassNameW(hwnd, cls_buf, 128)
                            if cls_buf.value != "Chrome_WidgetWin_1":
                                return True
                            t_len = user32.GetWindowTextLengthW(hwnd)
                            t_buf = ctypes.create_unicode_buffer(t_len + 2)
                            user32.GetWindowTextW(hwnd, t_buf, t_len + 2)
                            w_title = (t_buf.value or "").strip()
                            w_lower = w_title.lower()
                            if not w_title:
                                return True
                            # AI生成用の別ウィンドウは対象外
                            if any(ai_k in w_lower for ai_k in ("duck.ai", "duckduckgo", "gemini", "chatgpt", "claude", "grok.com")):
                                return True
                            if title_key and title_key in w_lower:
                                matched_hwnds.append(hwnd)
                            elif any(br_k in w_lower for br_k in (" / x", "x - ", "google chrome", "microsoft edge", "chromium")):
                                fallback_hwnds.append(hwnd)
                        except Exception:
                            pass
                        return True

                    cb = WNDENUMPROC(_enum_cb)
                    user32.EnumWindows(cb, 0)
                    target_hwnd = matched_hwnds[0] if matched_hwnds else (fallback_hwnds[0] if fallback_hwnds else 0)
                    if target_hwnd:
                        if user32.IsIconic(target_hwnd):
                            user32.ShowWindow(target_hwnd, 9)  # SW_RESTORE
                        if not user32.IsZoomed(target_hwnd):
                            user32.ShowWindow(target_hwnd, 3)  # SW_MAXIMIZE
                        fg_hwnd = user32.GetForegroundWindow()
                        cur_tid = kernel32.GetCurrentThreadId()
                        fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
                        tgt_tid = user32.GetWindowThreadProcessId(target_hwnd, None)
                        attached_fg = False
                        attached_tgt = False
                        if fg_tid and cur_tid and fg_tid != cur_tid:
                            try:
                                attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
                            except Exception:
                                attached_fg = False
                        if tgt_tid and cur_tid and tgt_tid != cur_tid:
                            try:
                                attached_tgt = bool(user32.AttachThreadInput(cur_tid, tgt_tid, True))
                            except Exception:
                                attached_tgt = False
                        try:
                            user32.BringWindowToTop(target_hwnd)
                            ok_fg = bool(user32.SetForegroundWindow(target_hwnd))
                            if not ok_fg:
                                try:
                                    user32.SwitchToThisWindow(target_hwnd, True)
                                except Exception:
                                    pass
                            if not user32.IsZoomed(target_hwnd):
                                user32.ShowWindow(target_hwnd, 3)
                        finally:
                            if attached_tgt:
                                try:
                                    user32.AttachThreadInput(cur_tid, tgt_tid, False)
                                except Exception:
                                    pass
                            if attached_fg:
                                try:
                                    user32.AttachThreadInput(cur_tid, fg_tid, False)
                                except Exception:
                                    pass
                except Exception:
                    pass

            page.bring_to_front()
            try:
                page.evaluate("() => { try { window.focus(); } catch (e) {} }")
            except Exception:
                pass
            return True
        except Exception:
            return False

    def is_passcode_prompt_active(self) -> bool:
        """パスコード入力画面・暗号化解除モーダルが現在表示されているかを厳密に判定"""
        page = self.ensure_page()
        try:
            cur_url = page.url.lower()
            # 検索結果画面、タイムラインなどは絶対にパスコード画面ではない
            if "/search" in cur_url or "/explore" in cur_url:
                return False

            # 専用PIN画面 (/i/chat/pin, /pin/recovery)
            if "/chat/pin" in cur_url or "/pin/recovery" in cur_url or "/i/chat/pin" in cur_url:
                return True

            # モーダルダイアログ (div[role="dialog"], div[aria-modal="true"])
            # ※ primaryColumn や main への広域マッチは誤爆（検索バーやツイート本文検知）を引き起こすため完全廃止
            dialogs = page.locator('div[role="dialog"], div[aria-modal="true"]')
            if dialogs.count() > 0:
                for i in range(min(dialogs.count(), 3)):
                    try:
                        d = dialogs.nth(i)
                        if not d.is_visible():
                            continue
                        d_text = d.inner_text()
                        # 「新しいメッセージ」モーダル等は除外
                        if any(ex in d_text for ex in ["新しいメッセージ", "新しいメッセージを送信", "新規メッセージ", "名前またはユーザー名を検索", "グループを作成", "Search people"]):
                            continue
                        pin_keywords = [
                            "パスコードを入力", "暗号化の鍵をバックアップ", "数字4桁のパスコード",
                            "パスコードを忘れた場合", "以前のメッセージを復号", "暗号化キーを回復するためのパスコード",
                            "暗号化されたダイレクトメッセージ",
                            "Enter passcode", "Enter your passcode", "Forgot passcode", "4-digit passcode"
                        ]
                        if any(kw in d_text for kw in pin_keywords):
                            return True
                    except Exception:
                        pass
        except Exception:
            pass
        return False

    def handle_passcode_prompt(self, passcode: str = "", account_id: str = "", context_label: str = "認証/暗号化") -> bool:
        """
        X上の各種パスコード・暗号化DM PIN・2要素認証コード・確認コードの自動検知＆高精度入力
        - パスコードモーダル・PIN画面内部のみにスコープを限定（★検索バー input[data-testid="SearchBox_Search_Input"] を絶対に触らない）
        - 4つの円形セルUIに対して第1円フォーカス＋物理キーボード打鍵＋Reactイベント結合で100%確実に入力
        - 失敗時もURLスタックを防止し、自動で画面を元に戻す
        """
        page = self.ensure_page()
        try:
            if passcode:
                p_str = str(passcode).strip().strip("'").strip('"')
                if p_str.endswith(".0") and p_str[:-2].isdigit():
                    passcode = p_str[:-2]
                else:
                    passcode = p_str

            # 1. 身元確認 (電話番号/メールアドレス/ユーザー名入力要求)
            id_challenge = page.locator('input[data-testid="ocfEnterTextTextInput"], input[name="text"]')
            if id_challenge.count() > 0:
                body_text = ""
                try:
                    body_text = page.locator("body").inner_text()
                except Exception:
                    pass
                if any(w in body_text for w in ["電話番号", "ユーザー名", "メールアドレス", "phone", "username", "email", "異常な"]):
                    print(f"   🔍 [{context_label}] 身元確認画面を検出。アカウントID (@{account_id}) を自動入力します...", flush=True)
                    self.human_type(id_challenge.first, account_id)
                    time.sleep(0.5)
                    page.keyboard.press("Enter")
                    time.sleep(3)

            # 2. パスコード・暗号化PIN要求が表示されているか確認
            if not self.is_passcode_prompt_active():
                return False

            if not passcode:
                # 保存済みパスコード一覧からの探索 (大文字小文字・@有無を柔軟マッチ)
                try:
                    from db_manager import get_saved_passcodes
                    saved_p = get_saved_passcodes(self.base_dir)
                    clean_acc = normalize_screen_name(account_id).lower()
                    for k, v in saved_p.items():
                        if normalize_screen_name(k).lower() == clean_acc or str(k).strip().lstrip("@").lower() == clean_acc:
                            passcode = str(v).strip()
                            self.current_passcode = passcode
                            break
                    if not passcode and len(saved_p) == 1:
                        passcode = str(list(saved_p.values())[0]).strip()
                        self.current_passcode = passcode
                except Exception:
                    pass

            # パスコードが未設定の場合の手動入力待機（※フリーズ防止のためポップアップは出さず、ブラウザ上で10秒監視）
            if not passcode:
                print(f"   ⚠️ [{context_label}] パスコード入力画面を検出しましたが、パスコードが未登録です。", flush=True)
                print(f"   👉 ブラウザ画面上で4桁のパスコードを手動入力してください（10秒間監視します）...", flush=True)
                for wait_i in range(10):
                    time.sleep(1.0)
                    try:
                        captured = page.evaluate('''() => {
                            const modal = document.querySelector('div[role="dialog"], div[aria-modal="true"], main[role="main"]') || document.body;
                            const inps = Array.from(modal.querySelectorAll('input')).filter(el => {
                                if (el.matches('[data-testid*="Search" i], [placeholder*="検索" i], [placeholder*="Search" i]')) return false;
                                const t = (el.type || 'text').toLowerCase();
                                return !['checkbox', 'radio', 'submit', 'button', 'file', 'hidden'].includes(t);
                            });
                            return inps.map(i => i.value).join('').trim();
                        }''')
                        if captured and len(captured) >= 4 and captured.isdigit():
                            passcode = captured[:4]
                            self.current_passcode = passcode
                    except Exception:
                        pass

                    if not self.is_passcode_prompt_active():
                        print(f"   🎉 [{context_label}] 手動入力によるパスコード解除を確認しました！", flush=True)
                        if passcode and account_id:
                            try:
                                from db_manager import save_account_passcode, update_excel_passcode
                                save_account_passcode(self.base_dir, account_id, passcode)
                                update_excel_passcode(self.base_dir, account_id, passcode)
                                print(f"   💾 [{context_label}] 手動入力されたパスコード ({passcode}) を永続キャッシュ保存しました！次回以降は完全自動になります。", flush=True)
                            except Exception:
                                pass
                        self.save_storage_state()
                        return True

                print(f"   ❌ [{context_label}] パスコード解除がタイムアウトしました。スタック防止のため画面を戻します。", flush=True)
                try:
                    page.goto("https://x.com/home", wait_until="domcontentloaded")
                    time.sleep(1.5)
                except Exception:
                    pass
                return False

            clean_pin = str(passcode).strip()[:4]
            masked = "*" * len(clean_pin)
            print(f"   🔐 [{context_label}] パスコード画面を検出！登録パスコード ({masked} / {len(clean_pin)}桁) の自動解除を実行します...", flush=True)

            for attempt in range(1, 4):
                if attempt > 1:
                    print(f"   🔄 [{context_label}] パスコード入力再試行 ({attempt}/3回目)...", flush=True)
                    time.sleep(1.0)

                # 1. ブラウザウィンドウの最前面化
                try:
                    page.bring_to_front()
                except Exception:
                    pass

                # 2. 検索バーにフォーカスが当たっていた場合は即座に解除（検索誤爆を100%防止）
                try:
                    page.evaluate('''() => {
                        const act = document.activeElement;
                        if (act && (act.matches('input[data-testid*="Search" i]') || act.matches('input[placeholder*="検索" i]') || act.matches('input[placeholder*="Search" i]'))) {
                            act.blur();
                        }
                    }''')
                except Exception:
                    pass

                # 3. パスコードモーダル（または全画面PINコンテナ）の限定特定
                # ※ ページ全体の input (特に検索バー input[data-testid="SearchBox_Search_Input"]) は絶対に触らない
                modal_ready = False
                try:
                    modal_target = page.evaluate('''() => {
                        // A. パスコードモーダルダイアログ
                        const dialogs = Array.from(document.querySelectorAll('div[role="dialog"], div[aria-modal="true"]'));
                        let modal = dialogs.find(d => {
                            const txt = d.innerText || '';
                            return txt.includes('パスコード') || txt.includes('暗号化キー') || txt.includes('passcode') || txt.includes('復号');
                        });
                        
                        // B. 全画面 /i/chat/pin 画面
                        if (!modal && window.location.href.includes('/pin')) {
                            modal = document.querySelector('main[role="main"]') || document.body;
                        }

                        if (!modal) {
                            return { found: false };
                        }

                        // モーダル内の円枠 (border-radius: 50%) を特定
                        const allNodes = Array.from(modal.querySelectorAll('div, span, button, input'));
                        const roundNodes = allNodes.filter(el => {
                            const r = el.getBoundingClientRect();
                            if (r.width < 15 || r.width > 80 || r.height < 15 || r.height > 80) return false;
                            const s = window.getComputedStyle(el);
                            const br = s.borderRadius;
                            const isRound = br.includes('50%') || br.includes('9999px') || parseInt(br, 10) >= 15;
                            return isRound && Math.abs(r.width - r.height) < 12;
                        });

                        if (roundNodes.length >= 4) {
                            roundNodes.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
                            const r0 = roundNodes[0].getBoundingClientRect();
                            return { 
                                found: true, 
                                method: 'circles', 
                                x: r0.left + r0.width / 2, 
                                y: r0.top + r0.height / 2 
                            };
                        }

                        // モーダル内の「暗号化キーを回復」と「パスコードを忘れた場合」の中間位置
                        const sub = Array.from(modal.querySelectorAll('*')).find(el => el.textContent && el.textContent.includes('暗号化キーを回復'));
                        const forgot = Array.from(modal.querySelectorAll('*')).find(el => el.textContent && el.textContent.includes('パスコードを忘れた場合'));
                        if (sub && forgot) {
                            const sr = sub.getBoundingClientRect();
                            const fr = forgot.getBoundingClientRect();
                            const cy = (sr.bottom + fr.top) / 2;
                            const cx = (sr.left + sr.right) / 2 - 90; // 第1円の位置
                            return { found: true, method: 'midpoint', x: cx, y: cy };
                        }

                        // モーダル内部限定の input (検索バーは除外)
                        const modalInps = Array.from(modal.querySelectorAll('input')).filter(el => {
                            if (el.matches('[data-testid*="Search" i], [placeholder*="検索" i], [placeholder*="Search" i]')) return false;
                            const t = (el.type || 'text').toLowerCase();
                            return !['checkbox', 'radio', 'submit', 'button', 'file', 'hidden'].includes(t);
                        });
                        if (modalInps.length > 0) {
                            const ir = modalInps[0].getBoundingClientRect();
                            return { found: true, method: 'modal_input', x: ir.left + ir.width / 2, y: ir.top + ir.height / 2 };
                        }

                        return { found: false };
                    }''')

                    if modal_target and modal_target.get("found"):
                        modal_ready = True
                        page.mouse.click(modal_target["x"], modal_target["y"])
                        time.sleep(0.2)
                except Exception:
                    pass

                # 4. モーダル内部限定の input 要素があれば直接入力（※検索バーは絶対に除外）
                try:
                    modal_locator = page.locator('div[role="dialog"]:has-text("パスコード"), div[aria-modal="true"]:has-text("パスコード"), main[role="main"]')
                    if modal_locator.count() > 0:
                        m_scope = modal_locator.first
                        m_inps = m_scope.locator('input:not([data-testid*="Search"]):not([placeholder*="検索"]):not([placeholder*="Search"])').all()
                        if len(m_inps) >= 4:
                            for idx, d in enumerate(clean_pin):
                                try:
                                    m_inps[idx].click(force=True)
                                    m_inps[idx].fill(d)
                                    time.sleep(0.08)
                                except Exception:
                                    pass
                        elif len(m_inps) > 0:
                            try:
                                m_inps[0].click(force=True)
                                m_inps[0].fill(clean_pin)
                                time.sleep(0.1)
                            except Exception:
                                pass
                except Exception:
                    pass

                # 5. バックスペースでクリアして物理キー打鍵 (1桁ずつ確実に送信)
                for _ in range(6):
                    page.keyboard.press("Backspace")
                    time.sleep(0.04)

                for digit in clean_pin:
                    page.keyboard.press(digit)
                    time.sleep(0.12)

                # 6. React内部ディスパッチ（※イベント対象はモーダル限定）
                try:
                    page.evaluate('''(pin) => {
                        const dialogs = Array.from(document.querySelectorAll('div[role="dialog"], div[aria-modal="true"]'));
                        let modal = dialogs.find(d => {
                            const txt = d.innerText || '';
                            return txt.includes('パスコード') || txt.includes('暗号化キー') || txt.includes('passcode') || txt.includes('復号');
                        });
                        if (!modal && window.location.href.includes('/pin')) {
                            modal = document.querySelector('main[role="main"]');
                        }
                        if (!modal) return;

                        // モーダル内部の input にプロトタイプセッター適用
                        const modalInps = Array.from(modal.querySelectorAll('input')).filter(el => {
                            if (el.matches('[data-testid*="Search" i], [placeholder*="検索" i], [placeholder*="Search" i]')) return false;
                            const t = (el.type || 'text').toLowerCase();
                            return !['checkbox', 'radio', 'submit', 'button', 'file', 'hidden'].includes(t);
                        });

                        const setNativeValue = (element, val) => {
                            try {
                                const valueSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
                                const prototype = Object.getPrototypeOf(element);
                                const protoSetter = Object.getOwnPropertyDescriptor(prototype, 'value')?.set;
                                if (protoSetter && valueSetter !== protoSetter) {
                                    protoSetter.call(element, val);
                                } else if (valueSetter) {
                                    valueSetter.call(element, val);
                                } else {
                                    element.value = val;
                                }
                                element.dispatchEvent(new Event('input', { bubbles: true, cancelable: true }));
                                element.dispatchEvent(new Event('change', { bubbles: true, cancelable: true }));
                            } catch(e) {}
                        };

                        if (modalInps.length >= 4) {
                            for (let i = 0; i < 4; i++) {
                                modalInps[i].focus();
                                setNativeValue(modalInps[i], pin[i] || '');
                            }
                        } else if (modalInps.length > 0) {
                            modalInps[0].focus();
                            setNativeValue(modalInps[0], pin);
                        }

                        // モーダル内部の要素のみにキーイベントをディスパッチ
                        const target = modal.contains(document.activeElement) ? document.activeElement : modal;
                        for (let i = 0; i < pin.length; i++) {
                            const ch = pin[i];
                            const code = 'Digit' + ch;
                            const keyCode = 48 + parseInt(ch, 10);
                            const evOpts = { key: ch, code: code, keyCode: keyCode, which: keyCode, bubbles: true, cancelable: true };
                            target.dispatchEvent(new KeyboardEvent('keydown', evOpts));
                            target.dispatchEvent(new KeyboardEvent('keypress', evOpts));
                            target.dispatchEvent(new InputEvent('beforeinput', { data: ch, inputType: 'insertText', bubbles: true }));
                            target.dispatchEvent(new InputEvent('input', { data: ch, inputType: 'insertText', bubbles: true }));
                            target.dispatchEvent(new KeyboardEvent('keyup', evOpts));
                        }
                    }''', clean_pin)
                except Exception:
                    pass

                # 7. モーダル内部の確認ボタンがあればクリック (※盲目的なEnter打鍵は検索実行を招くため行わない)
                time.sleep(0.4)
                try:
                    confirm_btn = page.locator('div[role="dialog"] button:has-text("次へ"), div[role="dialog"] button:has-text("確認"), div[role="dialog"] button:has-text("ロック解除"), div[role="dialog"] button:has-text("Unlock"), [data-testid="confirmationSheetConfirm"]')
                    if confirm_btn.count() > 0 and confirm_btn.first.is_visible():
                        confirm_btn.first.click()
                except Exception:
                    pass

                # 8. 解除完了の厳格な確認待機（最大6秒ポーリング）
                start_check = time.time()
                unlocked_confirmed = False
                while time.time() - start_check < 6.0:
                    time.sleep(0.6)
                    if not self.is_passcode_prompt_active():
                        time.sleep(1.2)
                        if not self.is_passcode_prompt_active():
                            unlocked_confirmed = True
                            break

                if unlocked_confirmed:
                    print(f"   🎉 [{context_label}] パスコード認証が成功し、暗号化解除を確認しました！", flush=True)
                    if passcode and account_id:
                        try:
                            from db_manager import save_account_passcode, update_excel_passcode
                            save_account_passcode(self.base_dir, account_id, passcode)
                            update_excel_passcode(self.base_dir, account_id, passcode)
                            print(f"   💾 [{context_label}] パスコードを永続キャッシュ保存しました。", flush=True)
                        except Exception:
                            pass
                    self.save_storage_state()
                    return True
                else:
                    print(f"   ⚠️ [{context_label}] パスコード画面がまだ表示されています（試行 {attempt}/3）。", flush=True)

            print(f"   ❌ [{context_label}] パスコードの自動解除に失敗しました。スタック防止のため安全に画面を戻します。", flush=True)
            try:
                page.goto("https://x.com/home", wait_until="domcontentloaded")
                time.sleep(1.5)
            except Exception:
                pass
            return False
        except Exception as ex:
            print(f"   ⚠️ [{context_label}] パスコード処理中にエラー: {ex}", flush=True)
        return False

    def _find_login_input(self, page: Page, is_password: bool = False):
        """
        X (Twitter) のログイン画面・オンボーディング画面の入力欄を高精度に自動検出
        /i/flow/login および /i/jf/onboarding/web?mode=login の両方に完全対応
        """
        if is_password:
            selectors = [
                'input[type="password"]',
                'input[name="password"]',
                'input[autocomplete="current-password"]',
                'input[autocomplete="password"]',
                'label:has-text("パスワード") input',
                'label:has-text("Password" i) input',
                'input[placeholder*="パスワード"]',
                'input[placeholder*="Password" i]',
                'div[role="dialog"] input[type="password"]',
            ]
        else:
            selectors = [
                'label:has-text("メールアドレス") input',
                'label:has-text("ユーザー名") input',
                'label:has-text("username" i) input',
                'label:has-text("email" i) input',
                'label:has-text("phone" i) input',
                'input[autocomplete="username"]',
                'input[name="text"]',
                'input[name="username"]',
                'input[name="identifier"]',
                'input[placeholder*="ユーザー名"]',
                'input[placeholder*="メール"]',
                'input[placeholder*="電話"]',
                'input[placeholder*="username" i]',
                'input[placeholder*="email" i]',
                'input[placeholder*="phone" i]',
                'div[role="dialog"] input[type="text"]',
                'div[role="dialog"] input:not([type="hidden"]):not([type="checkbox"]):not([type="radio"])',
                'main input[type="text"]',
                'input[type="text"]',
                'input[type="email"]',
                'input:not([type="hidden"]):not([type="checkbox"]):not([type="radio"]):not([data-testid*="Search"])'
            ]

        for sel in selectors:
            try:
                loc = page.locator(sel)
                cnt = loc.count()
                for i in range(cnt):
                    item = loc.nth(i)
                    if item.is_visible():
                        return item
            except Exception:
                continue

        # JavaScriptによるDOM走査フォールバック
        try:
            found_sel = page.evaluate('''(isPw) => {
                const inps = Array.from(document.querySelectorAll('input:not([type="hidden"]):not([type="checkbox"]):not([type="radio"])')).filter(el => {
                    if (el.matches('[data-testid*="Search" i], [placeholder*="検索" i], [placeholder*="Search" i]')) return false;
                    return el.offsetParent !== null;
                });
                for (let i = 0; i < inps.length; i++) {
                    const el = inps[i];
                    const t = (el.type || 'text').toLowerCase();
                    if (isPw && (t === 'password' || el.name === 'password')) {
                        el.setAttribute('data-target-input', 'password');
                        return 'input[data-target-input="password"]';
                    }
                    if (!isPw && t !== 'password') {
                        el.setAttribute('data-target-input', 'username');
                        return 'input[data-target-input="username"]';
                    }
                }
                return null;
            }''', is_password)
            if found_sel:
                return page.locator(found_sel).first
        except Exception:
            pass

        return None

    def _safe_fill_input(self, locator, value: str):
        """
        Reactの制御されたコンポーネント (Controlled Input) に値を確実に反映させ、
        プロトタイプセッターおよび input / change イベントを発火して
        「続ける」「ログイン」ボタンの非活性(disabled)状態を即座に解除する。
        """
        page = self.ensure_page()
        try:
            locator.scroll_into_view_if_needed(timeout=3000)
        except Exception:
            pass

        # 1. クリック＆フォーカス
        try:
            locator.click(force=True, timeout=3000)
            locator.focus()
            time.sleep(0.15)
        except Exception:
            pass

        # 2. 全選択してクリア
        try:
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            locator.fill("")
            time.sleep(0.05)
        except Exception:
            pass

        # 3. 1文字ずつリアルタイピング (React controlled inputの状態更新・続けるボタン活性化に最適)
        typed_ok = False
        try:
            locator.press_sequentially(value, delay=25)
            time.sleep(0.15)
            if locator.input_value() == value:
                typed_ok = True
        except Exception:
            pass

        # 4. Playwrightネイティブ入力 + React内部状態更新フォールバック
        if not typed_ok:
            try:
                locator.fill(value)
                time.sleep(0.1)
            except Exception:
                pass
            try:
                locator.evaluate('''(el, val) => {
                    el.focus();
                    const valueSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value')?.set;
                    const prototype = Object.getPrototypeOf(el);
                    const protoSetter = Object.getOwnPropertyDescriptor(prototype, 'value')?.set;
                    if (protoSetter && valueSetter !== protoSetter) {
                        protoSetter.call(el, val);
                    } else if (valueSetter) {
                        valueSetter.call(el, val);
                    } else {
                        el.value = val;
                    }
                    el.dispatchEvent(new Event('input', { bubbles: true, cancelable: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true, cancelable: true }));
                }''', value)
            except Exception:
                pass

        # 5. もし値が反映されていなければ物理キーボードで直接タイピング
        try:
            current_val = locator.input_value()
            if not current_val:
                page.keyboard.type(value, delay=35)
                time.sleep(0.1)
        except Exception:
            pass

        # 6. キーボード打鍵イベントも補助発火
        try:
            page.keyboard.press("End")
        except Exception:
            pass
        time.sleep(0.25)

    def _click_next_or_submit(self, page: Page, is_login_submit: bool = False, anchor_locator=None) -> bool:
        """
        入力欄の下にある「続ける」「次へ」「ログイン」「Log in」ボタンを正確に検索してクリック。
        「電話番号で続ける」「Googleで続ける」「Appleで続ける」は確実に除外する。
        見つからない場合は Enter キーを押下。
        """
        excluded_terms = [
            "電話番号", "phone", "google", "apple", "グーグル", "アップル",
            "パスワードをお忘れ", "forgot", "アカウントを作成", "sign up", "create"
        ]

        anchor_y = None
        if anchor_locator is not None:
            try:
                box = anchor_locator.bounding_box()
                if box:
                    anchor_y = box["y"]
            except Exception:
                pass

        if is_login_submit:
            selectors = [
                'button[data-testid="LoginForm_Login_Button"]',
                'button:text-is("ログイン")',
                'button:text-is("Log in")',
                'div[role="button"]:text-is("ログイン")',
                'div[role="button"]:text-is("Log in")',
                'button:text-is("続ける")',
                'button:text-is("Continue")',
                'div[role="button"]:text-is("続ける")',
                'div[role="button"]:text-is("Continue")',
                'button:text-is("次へ")',
                'button:text-is("Next")',
                'button[type="submit"]',
            ]
        else:
            selectors = [
                'button:text-is("続ける")',
                'button:text-is("Continue")',
                'div[role="button"]:text-is("続ける")',
                'div[role="button"]:text-is("Continue")',
                'button:text-is("次へ")',
                'button:text-is("Next")',
                'div[role="button"]:text-is("次へ")',
                'div[role="button"]:text-is("Next")',
                'button[data-testid*="next" i]',
                'div[data-testid*="next" i]',
                'button[type="submit"]',
            ]

        def _is_excluded(el) -> bool:
            try:
                txt = (el.inner_text() or el.get_attribute("value") or "").strip().lower()
                return any(ex in txt for ex in excluded_terms)
            except Exception:
                return False

        # 入力欄の下にあるボタンを優先して探す (ボタン活性化を最大2秒待機)
        for _wait in range(4):
            candidates_found = []
            for sel in selectors:
                try:
                    btn = page.locator(sel)
                    cnt = btn.count()
                    for i in range(cnt):
                        item = btn.nth(i)
                        if not item.is_visible() or _is_excluded(item):
                            continue
                        is_below = True
                        dist_y = 0.0
                        if anchor_y is not None:
                            try:
                                b_box = item.bounding_box()
                                if b_box:
                                    dist_y = b_box["y"] - anchor_y
                                    is_below = dist_y >= -10.0
                            except Exception:
                                pass
                        candidates_found.append((0 if is_below else 1, abs(dist_y), item))
                except Exception:
                    continue

            if candidates_found:
                candidates_found.sort(key=lambda x: (x[0], x[1]))
                for _, _, target_btn in candidates_found:
                    try:
                        if target_btn.is_disabled():
                            continue
                    except Exception:
                        pass
                    try:
                        target_btn.click(timeout=3000)
                        return True
                    except Exception:
                        try:
                            target_btn.click(force=True, timeout=3000)
                            return True
                        except Exception:
                            pass
            time.sleep(0.5)

        # JSによる精密クリック実行 (電話番号/Google/Appleを除外し、入力欄の下にある「続ける」を最優先)
        try:
            clicked = page.evaluate('''(args) => {
                const isLogin = args.isLogin;
                const anchorY = args.anchorY;
                const exactCandidates = isLogin
                    ? ['ログイン', 'log in', '続ける', 'continue', '次へ', 'next']
                    : ['続ける', 'continue', '次へ', 'next'];
                const excluded = ['電話番号', 'phone', 'google', 'apple', 'グーグル', 'アップル', 'パスワードをお忘れ', 'forgot', 'アカウントを作成', 'sign up', 'create'];

                const btns = Array.from(document.querySelectorAll('button, div[role="button"], input[type="submit"]')).filter(b => b.offsetParent !== null);
                const scored = [];
                for (const b of btns) {
                    const txt = (b.innerText || b.value || '').trim().toLowerCase();
                    if (!txt) continue;
                    if (excluded.some(ex => txt.includes(ex))) continue;

                    const isExact = exactCandidates.includes(txt);
                    const isPartial = !isExact && exactCandidates.some(c => txt.includes(c));
                    if (!isExact && !isPartial) continue;

                    const rect = b.getBoundingClientRect();
                    const isBelow = (anchorY === null) ? true : (rect.top >= anchorY - 10);
                    const dist = (anchorY === null) ? 0 : Math.abs(rect.top - anchorY);
                    scored.push({
                        btn: b,
                        score: (isExact ? 0 : 10000) + (isBelow ? 0 : 5000) + dist
                    });
                }
                if (scored.length > 0) {
                    scored.sort((a, b) => a.score - b.score);
                    const target = scored[0].btn;
                    target.removeAttribute('disabled');
                    target.setAttribute('aria-disabled', 'false');
                    target.click();
                    return true;
                }
                return false;
            }''', {"isLogin": is_login_submit, "anchorY": anchor_y})
            if clicked:
                return True
        except Exception:
            pass

        # セレクタで見つからない場合は Enter キー
        try:
            page.keyboard.press("Enter")
            return True
        except Exception:
            pass
        return False

    def login(self, account_id: str, auth_token: str = "", password: str = "", passcode: str = "") -> bool:
        """
        プロファイル・セッションID・ID/PWハイブリッドログイン
        1. 永続プロファイル内の既存ログインセッションを確認 (すでにログイン中なら即座に継続)
        2. セッションID (auth_token) がある場合: まずCookieログインを試行
           - 成功時: プロファイルにセッション同期して即完了
           - 失敗時 (無効・期限切れ・強制ログアウト等): 自動的にID・PWログインへフォールバック
        3. セッションID未設定時、またはセッションIDでログインできない場合:
           ID・パスワードによる自動フォームログインを実行し、プロファイルに永続保存
           - /i/flow/login および /i/jf/onboarding/web?mode=login の両UIに対応
           - 「メールアドレスまたはユーザー名」入力欄への確実な自動入力と「続ける」ボタン押下
           - パスワード入力欄への自動入力と「ログイン」ボタン押下
        4. 2FA等の追加確認時は手動入力待ち受け (最大60秒ポーリング検知)
        """
        self.last_login_failure_reason = ""
        self.last_login_failure_critical = False
        self.current_account_id = account_id
        self.activate_window()
        if passcode:
            self.current_passcode = str(passcode).strip()
        elif not self.current_passcode:
            try:
                from db_manager import get_saved_passcodes
                saved_p = get_saved_passcodes(self.base_dir)
                clean_acc = normalize_screen_name(account_id).lower()
                for k, v in saved_p.items():
                    if normalize_screen_name(k).lower() == clean_acc or str(k).strip().lstrip("@").lower() == clean_acc:
                        self.current_passcode = str(v).strip()
                        break
            except Exception:
                pass
        passcode = passcode or self.current_passcode

        page = self.ensure_page()

        # -------------------------------------------------------------
        # 1. 永続プロファイル内の既存ログインセッション確認
        # -------------------------------------------------------------
        print(f"🔑 [@{account_id}] ブラウザプロファイルの既存ログイン状態を確認中...")
        try:
            page.goto("https://x.com/home", timeout=30000, wait_until="domcontentloaded")
            for idx in range(24):
                time.sleep(0.5)
                if self._is_logged_in(allow_url_fallback=(idx >= 6)):
                    print(f"✅ [@{account_id}] プロファイルの既存セッションを確認しました！（ログイン維持 / 再認証不要）")
                    self.save_storage_state(clear_rebind_flag=True)
                    return True
                lock_reason = self._detect_own_account_lock_or_suspension(page)
                if lock_reason:
                    self.last_login_failure_reason = lock_reason
                    self.last_login_failure_critical = True
                    print(f"⛔ [@{account_id}] {lock_reason} を検知したためログイン試行を即時中断し、自動休止対象にします。")
                    self.capture_error_screenshot("account_locked_or_suspended", account_id=account_id)
                    return False
                cur_url = page.url.lower()
                if "/login" in cur_url or "/flow/login" in cur_url or "mode=login" in cur_url or "/onboarding" in cur_url:
                    break
        except Exception:
            pass

        # -------------------------------------------------------------
        # 2. セッションID (auth_token) がある場合: まずCookie注入ログインを試行
        # -------------------------------------------------------------
        clean_token = auth_token.strip() if auth_token else ""
        if clean_token:
            print(f"🍪 [@{account_id}] セッションID (auth_token) によるログインを試行します...")
            try:
                self.context.add_cookies([
                    {
                        "name": "auth_token",
                        "value": clean_token,
                        "domain": ".x.com",
                        "path": "/",
                        "httpOnly": True,
                        "secure": True,
                        "sameSite": "Lax"
                    },
                    {
                        "name": "auth_token",
                        "value": clean_token,
                        "domain": ".twitter.com",
                        "path": "/",
                        "httpOnly": True,
                        "secure": True,
                        "sameSite": "Lax"
                    }
                ])
                page.goto("https://x.com/home", timeout=30000, wait_until="domcontentloaded")
                time.sleep(2.0)

                if self.is_passcode_prompt_active():
                    self.handle_passcode_prompt(passcode=passcode, account_id=account_id, context_label="Cookieログイン後認証")
                    time.sleep(2.0)

                if self._is_logged_in():
                    print(f"✅ [@{account_id}] セッションIDでのログインに成功しました！（プロファイルにセッション同期）")
                    self.save_storage_state(clear_rebind_flag=True)
                    return True
                else:
                    print(f"⚠️ [@{account_id}] セッションIDでのログインに失敗しました（失効または強制ログアウト検知）。")
            except Exception as e:
                print(f"⚠️ [@{account_id}] セッションID登録エラー: {e}")

        # -------------------------------------------------------------
        # 3. セッションIDがない場合、またはセッションIDでログインできない場合:
        #    ID・パスワードによる自動フォームログインを実行
        # -------------------------------------------------------------
        clean_pass = password.strip() if password else ""
        raw_acc_str = str(account_id or "").strip()
        if "@" in raw_acc_str and "." in raw_acc_str and not raw_acc_str.startswith("@"):
            target_username = raw_acc_str
        elif raw_acc_str.startswith("@"):
            target_username = raw_acc_str[1:].strip()
        else:
            target_username = raw_acc_str

        if not clean_token:
            print(f"ℹ️ [@{account_id}] セッションID (auth_token) が未設定のため、ID・パスワードで自動ログインします...")
        else:
            print(f"🔄 [@{account_id}] セッションIDでログインできないため、ID・パスワードによる自動ログインへ切り替えます...")

        # パスワードが渡されていない場合でも、保存済みキャッシュ等から探索
        if not clean_pass:
            try:
                from db_manager import get_saved_passcodes
                saved_p = get_saved_passcodes(self.base_dir)
                clean_acc = normalize_screen_name(account_id).lower()
                for k, v in saved_p.items():
                    if f"{clean_acc}_pw" == str(k).lower():
                        clean_pass = str(v).strip()
                        break
            except Exception:
                pass

        if not clean_pass:
            print(f"⚠️ [@{account_id}] プロファイルに有効なログインセッションがなく、auth_token・パスワードも未設定です。")
            print(f"💡 【初回登録の方法】『chrome_launcher.exe』（または『chrome_launcher.bat』）を起動し、")
            print(f"   プロファイル名に「{account_id}」を入力して正規 Google Chrome 上から手動ログインしてください。")
            print(f"   （一度ログインしてChromeを閉じれば、2回目以降は再ログイン不要で自動稼働します）")
        else:
            print(f"🔑 [@{account_id}] ID・パスワードによる自動フォームログインを開始します...")
            try:
                cur_url = page.url.lower()
                if not ("/login" in cur_url or "mode=login" in cur_url or "/i/flow/" in cur_url):
                    page.goto("https://x.com/i/flow/login", timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.0)

                user_input = None
                for _ in range(30):
                    user_input = self._find_login_input(page, is_password=False)
                    if user_input:
                        break
                    time.sleep(0.5)

                if user_input:
                    print(f"   📝 ユーザー名/アカウントID ({target_username}) を入力中...")
                    self._safe_fill_input(user_input, target_username)
                    time.sleep(0.6)

                    print("   👉 メールアドレスまたはユーザー名の下にある「続ける / 次へ」ボタンをクリックします...")
                    self._click_next_or_submit(page, is_login_submit=False, anchor_locator=user_input)
                    time.sleep(2.5)
                else:
                    print("   ℹ️ ユーザー名入力欄は既に通過しているか、直接パスワード入力画面です。")

                time.sleep(1.0)
                pass_check = self._find_login_input(page, is_password=True)
                if not pass_check:
                    challenge_input = self._find_login_input(page, is_password=False)
                    if challenge_input:
                        print(f"   🔍 追加の身元確認画面を検出。アカウントID (@{account_id}) を自動入力します...")
                        self._safe_fill_input(challenge_input, target_username)
                        time.sleep(0.5)
                        self._click_next_or_submit(page, is_login_submit=False, anchor_locator=challenge_input)
                        time.sleep(2.5)

                pass_input = None
                for _ in range(30):
                    pass_input = self._find_login_input(page, is_password=True)
                    if pass_input:
                        break
                    time.sleep(0.5)

                if pass_input:
                    print(f"   🔑 パスワードを自動入力中...")
                    self._safe_fill_input(pass_input, clean_pass)
                    time.sleep(0.6)

                    print("   🚀 「ログイン」ボタンをクリックします...")
                    self._click_next_or_submit(page, is_login_submit=True, anchor_locator=pass_input)
                    time.sleep(3.0)
                else:
                    print("   ℹ️ パスワード入力欄は検出されませんでした（既にログイン完了または追加認証待ち）。")

                if self.is_passcode_prompt_active():
                    self.handle_passcode_prompt(passcode=passcode, account_id=account_id, context_label="ログイン認証コード")
                    time.sleep(2.5)

                for _ in range(15):
                    if self._is_logged_in():
                        print(f"🎉 [@{account_id}] ID・パスワードでのログインが成功しました！セッション情報をプロファイルに永続保存します。")
                        self.save_storage_state(clear_rebind_flag=True)
                        return True
                    time.sleep(1.0)

            except Exception as e:
                print(f"   ⚠️ ID・パスワード フォームログイン試行エラー: {e}")

        # -------------------------------------------------------------
        # 4. 手動ログイン待ち受け救済 (ブラウザ画面上で手動ログインを待機)
        # -------------------------------------------------------------
        print(f"⏳ [@{account_id}] 画面上でログイン認証の完了を確認中（最大60秒待機）...")
        for wait_idx in range(30):
            lock_reason = self._detect_own_account_lock_or_suspension(page)
            if lock_reason:
                self.last_login_failure_reason = lock_reason
                self.last_login_failure_critical = True
                print(f"⛔ [@{account_id}] {lock_reason} を検知したため自動休止します。")
                self.capture_error_screenshot("account_locked_or_suspended", account_id=account_id)
                return False
            time.sleep(2.0)
            if self._is_logged_in():
                print(f"🎉 [@{account_id}] ログインが確認できました！セッション情報を永続プロファイルに保存します。")
                self.save_storage_state(clear_rebind_flag=True)
                return True
            if wait_idx % 5 == 0 and wait_idx > 0:
                print(f"   ⏳ ログイン完了を待機中... ({wait_idx * 2}/60秒)")

        # 5. 失敗時のガイダンス
        self.last_login_failure_reason = "ログイン認証失敗（セッション切れ・認証要求）"
        self.last_login_failure_critical = False
        print()
        print(f"❌ [@{account_id}] ログイン状態が確認できませんでした。")
        print("💡 【おすすめの解決方法】")
        print(f"   1. 初回アカウント登録は『chrome_launcher.exe』（または『chrome_launcher.bat』）を起動し、")
        print(f"      プロファイル名に「{account_id}」を入力して正規のGoogle Chromeで手動ログインしてください。")
        print("      （一度ログインしてChromeを閉じれば、2回目以降は再ログイン不要で自動稼働します）")
        print("   2. もし自動ログインを使う場合は『アカウント情報.xlsx』に auth_token または パスワード を記入してください。")
        print()
        self.capture_error_screenshot("login_failed", account_id=account_id)
        return False

    def _detect_own_account_lock_or_suspension(self, page: Page) -> str:
        """ログイン中アカウント自体の凍結・ロック・アクセス制限画面を検知"""
        if page is None:
            return ""
        try:
            url = (page.url or "").lower()
            if "/account/access" in url:
                return "LOCKED: アカウントアクセス制限・ロック画面(/account/access)"
            body = ""
            try:
                body = (page.locator("body").inner_text(timeout=1500) or "")[:1200]
            except Exception:
                pass
            if not body:
                return ""
            low = body.lower()
            if any(k in body for k in ("アカウントは凍結されています", "あなたのアカウントは凍結されました")) or "your account is suspended" in low or "account is suspended" in low:
                return "SUSPENDED: アカウント凍結検知"
            if any(k in body for k in ("アカウントがロックされました", "不正な操作が検出されたため", "アカウントの一部の機能が制限")) or "your account has been locked" in low:
                return "LOCKED: アカウントロック・機能制限検知"
        except Exception:
            pass
        return ""

    def _is_logged_in(self, allow_url_fallback: bool = True) -> bool:
        """ログイン状態の厳密判定 (偽陽性・偽陰性を完全防止)"""
        try:
            page = self.ensure_page()
            url = page.url.lower()

            # ログイン画面またはフロー中は未ログイン
            if "/login" in url or "/i/flow/" in url or "/logout" in url or "mode=login" in url or "/onboarding" in url:
                return False

            # 明確なログインボタンが表示されている場合は未ログイン
            try:
                if page.locator('a[data-testid="loginButton"], a[href="/login"]').count() > 0:
                    return False
            except Exception:
                pass

            # ログイン済み要素（サイドバー主要メニュー、DMリンク、アカウント切替ボタン、ポスト作成ボタン）
            try:
                if page.locator('a[data-testid="AppTabBar_DirectMessage_Link"], div[data-testid="SideNav_AccountSwitcher_Button"], button[data-testid="SideNav_NewTweet_Button"]').count() > 0:
                    return True
                if page.locator('nav[aria-label="主要メニュー"], nav[aria-label="Primary"]').count() > 0:
                    return True
            except Exception:
                pass

            # ホームURLかつリダイレクトされていない場合 (DOMロード猶予後のみ許可)
            if allow_url_fallback and ("x.com/home" in url or "twitter.com/home" in url):
                return True
        except:
            pass
        return False

    def _detect_unavailable_account_reason(self, page: Page) -> str:
        """現在の画面が「アカウント凍結」「存在しない（削除済み）」等の恒久利用不可状態かを高速判定"""
        if page is None:
            return ""
        try:
            loc = page.locator('[data-testid="emptyState"], [data-testid="error-detail"]')
            texts = []
            cnt = min(loc.count(), 4)
            for idx in range(cnt):
                try:
                    el = loc.nth(idx)
                    if el.is_visible():
                        texts.append(el.inner_text() or "")
                except Exception:
                    pass
            if not texts:
                # ステータス画面・プロフィール画面でemptyStateが出ない場合のフォールバック判定
                primary = page.locator('div[data-testid="primaryColumn"]')
                if primary.count() > 0:
                    try:
                        texts.append(primary.first.inner_text()[:800] or "")
                    except Exception:
                        pass
            combined = " ".join(texts)
            comb_lower = combined.lower()
            if any(k in combined for k in ("アカウントは凍結されています", "凍結されたアカウント")) or "account suspended" in comb_lower or "account is suspended" in comb_lower:
                return "アカウント凍結済み"
            if any(k in combined for k in ("このアカウントは存在しません", "アカウントが存在しません", "存在しません")) or "this account doesn't exist" in comb_lower or "this account doesn’t exist" in comb_lower:
                return "アカウントが存在しないか削除済み"
        except Exception:
            pass
        return ""

    def wait_for_profile_ready(self, target_screen_name: str, timeout: float = 20.0) -> bool:
        """
        プロフィールのReactハイドレーション・ヘッダーボタン（フォロー/DM等）の描画完了を確実に待機 (表示ラグ完全吸収)
        """
        page = self.ensure_page()
        self.activate_window()
        self.last_unavailable_reason = ""
        clean_target = normalize_screen_name(target_screen_name)
        if not clean_target:
            return False
        profile_url = f"https://x.com/{clean_target}"
        
        current_url = page.url.lower().split("?")[0].rstrip("/")
        is_already_on_page = current_url == f"https://x.com/{clean_target.lower()}" or current_url.endswith(f"/{clean_target.lower()}")
        if not is_already_on_page:
            print(f"🌐 ユーザーページにアクセス: {profile_url}")
            try:
                page.goto(profile_url, timeout=35000, wait_until="domcontentloaded")
            except Exception as e:
                print(f"⚠️ ページ遷移警告: {e}")
        
        print(f"   ⏳ プロフィール画面の描画完了を待機中 (@{clean_target} / 表示ラグ吸収)...")
        start_t = time.time()
        
        # 1. まず主要コンテナまたはUserNameが表示されるまで少し待機
        try:
            page.wait_for_selector('div[data-testid="primaryColumn"], div[data-testid="UserName"], div[role="main"]', timeout=8000)
        except Exception:
            pass

        while time.time() - start_t < timeout:
            # 0. エラー画面（問題が発生しました）またはレート制限警告の即時検知
            if self.detect_rate_limit_warning(page):
                return False

            if self.check_error_screen(page):
                print(f"   ⚠️ プロフィール画面（@{clean_target}）でエラー画面を検知。ページ内再試行を実行します...")
                self.recover_if_stuck(profile_url, "プロフィール画面読み込みエラー")
                page = self.ensure_page()
                start_t = time.time()
                time.sleep(2.0)
                continue

            # A. 存在しない / 凍結 / 制限アカウントの即時チェック
            unavail_reason = self._detect_unavailable_account_reason(page)
            if unavail_reason:
                self.last_unavailable_reason = unavail_reason
                print(f"   🚫 アカウント利用不可検知: {unavail_reason} (@{clean_target})")
                return False
            try:
                empty_state = page.locator('[data-testid="emptyState"], [data-testid="error-detail"]')
                if empty_state.count() > 0 and empty_state.first.is_visible():
                    err_txt = empty_state.first.inner_text()
                    if any(kw in err_txt for kw in ["制限", "ブロック"]):
                        print(f"   ⚠️ アカウント利用不可（{err_txt[:30]}）")
                        return False
            except Exception:
                pass

            # B. アクションボタン領域（フォロー/DM/プロフィール編集など）の出現チェック
            # ※ UserNameだけでなく、ボタン類（placementTracking等）がReactでマウントされるまで待つことで「フォローボタンなし」の誤判定を完全防止
            action_locators = [
                'div[data-testid="placementTracking"] button',
                'button[data-testid$="-follow"]',
                'button[data-testid$="-unfollow"]',
                'button[data-testid="sendDMFromProfile"]',
                'button:has-text("フォロー中")',
                'button:has-text("Following")',
                'button:has-text("プロフィールを編集")',
                'button:has-text("Edit profile")',
                'div[data-testid="placementTracking"]',
                'div[data-testid="UserProfileHeader_Items"]'
            ]
            action_ready = False
            for a_sel in action_locators:
                loc = page.locator(a_sel)
                if loc.count() > 0:
                    try:
                        if loc.first.is_visible():
                            action_ready = True
                            break
                    except Exception:
                        pass
            
            if action_ready:
                print(f"   ✨ プロフィール画面およびアクションボタンの描画完了を確認しました！(@{clean_target})")
                time.sleep(random.uniform(1.2, 1.8))  # Reactのイベントリスナー結合と描画安定のための待機
                return True

            # C. もし5秒以上経過してUserNameが表示されていれば、ページ下部のタイムライン等も確認
            if time.time() - start_t > 5.0:
                user_name_loc = page.locator('div[data-testid="UserName"]')
                if user_name_loc.count() > 0 and user_name_loc.first.is_visible():
                    # 既にフォローボタン等の探索準備ができているか
                    has_buttons = page.locator('div[role="main"] button').count() > 2
                    if has_buttons:
                        print(f"   ✨ プロフィール主要要素の描画完了を確認しました (@{clean_target})")
                        time.sleep(1.0)
                        return True

            time.sleep(0.4)
            
        print("   ⚠️ プロフィールの描画待機がタイムアウトしましたが、現状の画面で処理を続行します。")
        return False

    def get_profile_display_name(self, target_screen_name: str = "") -> str:
        """
        現在のプロフィール画面またはツイート画面からユーザーのアカウント名（表示名）を取得
        例: @genkaidesu03 の画面から「限界OLちゃん」を取得
        """
        page = self.ensure_page()
        clean_target = normalize_screen_name(target_screen_name).lower()
        
        # 1. document.title からの抽出 (Xのタイトルは「表示名 (@screen_name) / X」形式で最も確実・高速)
        try:
            cur_title = page.title()
            if cur_title:
                m = re.search(r'^(.*?)s*[(（]@?' + re.escape(clean_target) + r'[)）]', cur_title, re.IGNORECASE)
                if m:
                    cand = m.group(1).strip()
                    if cand and cand.lstrip("@").lower() != clean_target and not cand.startswith("@"):
                        return cand
                m2 = re.search(r'^(.*?)s*(?:/|on)s*(?:X|Twitter)$', cur_title, re.IGNORECASE)
                if m2:
                    t_cand = m2.group(1).strip()
                    m3 = re.search(r'^(.*?)s*[(（]@', t_cand)
                    if m3:
                        sub_cand = m3.group(1).strip()
                        if sub_cand and sub_cand.lstrip("@").lower() != clean_target:
                            return sub_cand
                    elif t_cand and t_cand.lstrip("@").lower() != clean_target and not t_cand.startswith("@"):
                        return t_cand
        except Exception:
            pass

        # 2. og:title メタタグからの抽出
        try:
            og_title = page.locator('meta[property="og:title"]').get_attribute("content")
            if og_title:
                m = re.search(r'^(.*?)s*[(（]@?' + re.escape(clean_target) + r'[)）]', og_title, re.IGNORECASE)
                if m:
                    cand = m.group(1).strip()
                    if cand and cand.lstrip("@").lower() != clean_target:
                        return cand
        except Exception:
            pass

        # 3. DOM: div[data-testid="UserName"]
        try:
            user_box = page.locator('div[data-testid="UserName"]')
            if user_box.count() > 0:
                raw_text = user_box.first.inner_text().strip()
                lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
                for line in lines:
                    line_clean = line.lstrip("@").strip().lower()
                    if line_clean == clean_target:
                        continue
                    if line.startswith("@") or line.startswith("·") or line.startswith("・"):
                        continue
                    if line in ["認証済みアカウント", "認証バッジ", "公式", "Verified account", "Verified", "Follows you", "フォローされています"]:
                        continue
                    if len(line) > 0:
                        return line
        except Exception:
            pass

        # 4. DOM: div[data-testid="User-Name"]
        try:
            user_box2 = page.locator('div[data-testid="User-Name"]')
            if user_box2.count() > 0:
                raw_text = user_box2.first.inner_text().strip()
                lines = [line.strip() for line in raw_text.splitlines() if line.strip()]
                for line in lines:
                    line_clean = line.lstrip("@").strip().lower()
                    if line_clean == clean_target or line.startswith("@") or line.startswith("·") or line.startswith("・"):
                        continue
                    if line in ["認証済みアカウント", "認証バッジ", "公式", "Verified account", "Verified"]:
                        continue
                    if len(line) > 0:
                        return line
        except Exception:
            pass

        # 5. primaryColumn h2 見出し
        try:
            h2_box = page.locator('div[data-testid="primaryColumn"] h2[role="heading"]')
            if h2_box.count() > 0:
                txt = h2_box.first.inner_text().strip()
                if txt and txt.lstrip("@").lower() != clean_target and not txt.startswith("@"):
                    return txt
        except Exception:
            pass

        return ""

    def extract_profile_info_from_current_page(self, expected_screen_name: str = "") -> str:
        """現在開いているX画面が対象ユーザーのプロフィールページなら、自己紹介・属性・フォロワー数等を抽出してキャッシュする"""
        clean_target = normalize_screen_name(expected_screen_name).lower()
        try:
            page = self.ensure_page()
            cur_url = (page.url or "").split("?")[0].split("#")[0].rstrip("/")
            if "/status/" in cur_url:
                return ""
            if clean_target:
                tail = cur_url.rsplit("/", 1)[-1].lstrip("@").lower()
                if tail != clean_target and page.locator('div[data-testid="UserDescription"]').count() == 0:
                    return ""
            res = page.evaluate("""() => {
                const parts = [];
                const bioEl = document.querySelector('div[data-testid="UserDescription"]');
                if (bioEl) {
                    const bio = (bioEl.innerText || '').trim().replace(/\\n+/g, ' / ');
                    if (bio) parts.push('自己紹介: ' + bio.slice(0, 280));
                }
                const headerItems = document.querySelector('div[data-testid="UserProfileHeader_Items"]');
                if (headerItems) {
                    const hTxt = (headerItems.innerText || '').trim().replace(/\\s+/g, ' ');
                    if (hTxt) parts.push('プロフィール欄: ' + hTxt.slice(0, 160));
                }
                const col = document.querySelector('div[data-testid="primaryColumn"]') || document;
                const followingLink = col.querySelector('a[href$="/following"]');
                const followersLink = col.querySelector('a[href$="/verified_followers"], a[href$="/followers"]');
                const statParts = [];
                if (followingLink) {
                    const ft = (followingLink.innerText || '').trim().replace(/\\s+/g, '');
                    if (ft) statParts.push(ft);
                }
                if (followersLink) {
                    const frt = (followersLink.innerText || '').trim().replace(/\\s+/g, '');
                    if (frt) statParts.push(frt);
                }
                if (statParts.length > 0) {
                    parts.push(statParts.join(' / '));
                }
                const userNameHdr = col.querySelector('[data-testid="UserName"]');
                if (userNameHdr && userNameHdr.querySelector('svg[data-testid="icon-verified"]')) {
                    parts.push('認証済みアカウント');
                }
                return parts.join(' | ');
            }""")
            info_txt = str(res or "").strip()
            if info_txt and clean_target:
                self._profile_info_cache[clean_target] = info_txt
            return info_txt
        except Exception:
            return ""

    def get_profile_info(self, target_screen_name: str = "", allow_navigate: bool = False) -> str:
        """対象ユーザーのプロフィール情報（自己紹介・属性・フォロー数等）をキャッシュまたはプロフィール画面から取得"""
        clean_target = normalize_screen_name(target_screen_name)
        key = clean_target.lower()
        if not key:
            return ""
        cached = self._profile_info_cache.get(key)
        if cached:
            return cached
        cur_info = self.extract_profile_info_from_current_page(clean_target)
        if cur_info:
            return cur_info
        if not allow_navigate:
            return ""
        try:
            self.wait_for_profile_ready(clean_target, timeout=12.0)
            if self.last_unavailable_reason:
                return ""
            return self.extract_profile_info_from_current_page(clean_target)
        except Exception:
            return ""

    def _collect_visible_profile_tweets(self, page: Page, expected_screen_name: str = "", max_recent_posts: int = 10) -> dict:
        """プロフィール画面上に現在描画されているポスト群を読み取る"""
        clean_target = normalize_screen_name(expected_screen_name)
        res_data = {
            "posts": [],
            "first_orig_url": "",
            "first_orig_text": "",
            "first_orig_media": "",
            "first_orig_quoted": "",
        }
        try:
            raw = page.evaluate("""(args) => {
                const maxPosts = Number(args.maxPosts || 10);
                const expAuthor = String(args.expAuthor || '').toLowerCase();
                const col = document.querySelector('div[data-testid="primaryColumn"]') || document;
                const arts = Array.from(col.querySelectorAll('article[data-testid="tweet"]'));
                const out = [];
                let firstOrigUrl = '';
                let firstOrigText = '';
                let firstOrigMedia = '';
                let firstOrigQuoted = '';
                for (const art of arts.slice(0, Math.max(24, maxPosts + 14))) {
                    try {
                        const fullTxt = (art.innerText || '');
                        const firstLines = fullTxt.split('\\n').slice(0, 3).join(' ');
                        if (/(?:^|\\s)(プロモーション|Promoted|広告)(?:\\s|$)/i.test(firstLines)) continue;

                        const sc = art.querySelector('[data-testid="socialContext"]');
                        const scTxt = sc ? (sc.innerText || '').trim() : '';
                        let isRepost = /リポスト|リツイート|Reposted|Retweeted/i.test(scTxt);
                        let isPinned = /固定|Pinned/i.test(scTxt);

                        if (!isRepost && expAuthor) {
                            const userBox = art.querySelector('[data-testid="User-Name"]');
                            if (userBox) {
                                const handles = Array.from(userBox.querySelectorAll('a[role="link"]'))
                                    .map(a => (a.getAttribute('href') || '').trim())
                                    .filter(h => h.startsWith('/') && !h.startsWith('/i/') && !h.includes('/status/'))
                                    .map(h => h.replace(/^\\/+/, '').split('/')[0].split('?')[0].toLowerCase())
                                    .filter(Boolean);
                                if (handles.length > 0 && !handles.includes(expAuthor)) {
                                    isRepost = true;
                                }
                            }
                        }

                        const ttNodes = Array.from(art.querySelectorAll('div[data-testid="tweetText"]'));
                        const tt = ttNodes.length > 0 ? ttNodes[0] : null;
                        const rawBody = tt ? (tt.innerText || '').trim() : '';
                        const txt = rawBody.replace(/\\s+/g, ' ');
                        if (!txt && ttNodes.length === 0) continue;

                        let quotedText = '';
                        if (ttNodes.length > 1) {
                            quotedText = (ttNodes[1].innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 180);
                        }

                        let mediaParts = [];
                        const photos = Array.from(art.querySelectorAll('[data-testid="tweetPhoto"] img'));
                        if (photos.length > 0) mediaParts.push(`画像${photos.length}枚`);
                        if (art.querySelector('[data-testid="videoPlayer"], video')) mediaParts.push('動画あり');
                        const cardEl = art.querySelector('[data-testid="card.wrapper"]');
                        if (cardEl) {
                            const cTxt = (cardEl.innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 50);
                            mediaParts.push(cTxt ? `リンクカード(${cTxt})` : 'リンクカード');
                        }
                        const mediaSummary = mediaParts.join(' / ');

                        let isReply = false;
                        if (txt && /^@[A-Za-z0-9_]{1,15}(?:[^A-Za-z0-9_]|$)/.test(txt)) isReply = true;
                        if (!isReply) {
                            const divs = art.querySelectorAll('div');
                            for (const d of divs) {
                                if (d.closest('[data-testid="tweetText"]') || d.closest('[data-testid="User-Name"]') || d.closest('[data-testid="card.wrapper"]')) continue;
                                const dt = (d.innerText || '').trim();
                                if (!dt || dt.length > 120) continue;
                                if (/^(返信先[:：]?|Replying to)\\s*@?/i.test(dt)) {
                                    isReply = true;
                                    break;
                                }
                            }
                        }

                        let tUrl = '';
                        const tm = art.querySelector('time');
                        const pa = tm ? tm.closest('a[href*="/status/"]') : art.querySelector('a[href*="/status/"]');
                        if (pa) {
                            const href = (pa.getAttribute('href') || '').split('?')[0].split('#')[0];
                            if (href.includes('/status/')) {
                                tUrl = href.startsWith('/') ? ('https://x.com' + href) : href;
                            }
                        }

                        let tag = '[ポスト]';
                        if (isPinned) tag = '[固定]';
                        else if (isRepost) tag = '[RT]';
                        else if (isReply) tag = '[返信]';

                        let summaryLine = tag + ' ' + (txt || '').slice(0, 180);
                        if (quotedText) summaryLine += ` [引用元: ${quotedText.slice(0, 80)}]`;
                        if (mediaSummary) summaryLine += ` (${mediaSummary})`;

                        out.push({ key: (tUrl || (tag + ':' + txt.slice(0, 80))).toLowerCase(), line: summaryLine, url: tUrl, rawBody, mediaSummary, quotedText, isRepost, isReply });

                        if (!firstOrigUrl && !firstOrigText && !isRepost && !isReply && txt) {
                            firstOrigUrl = tUrl;
                            firstOrigText = rawBody;
                            firstOrigMedia = mediaSummary;
                            firstOrigQuoted = quotedText;
                        }
                        if (out.length >= maxPosts + 4 && firstOrigText) break;
                    } catch (e) {}
                }
                return { out, firstOrigUrl, firstOrigText, firstOrigMedia, firstOrigQuoted };
            }""", {"maxPosts": int(max_recent_posts), "expAuthor": clean_target})
            if isinstance(raw, dict):
                res_data["posts"] = list(raw.get("out") or [])
                res_data["first_orig_url"] = str(raw.get("firstOrigUrl") or "").strip()
                res_data["first_orig_text"] = str(raw.get("firstOrigText") or "").strip()
                res_data["first_orig_media"] = str(raw.get("firstOrigMedia") or "").strip()
                res_data["first_orig_quoted"] = str(raw.get("firstOrigQuoted") or "").strip()
        except Exception:
            pass
        return res_data

    def extract_profile_snapshot_from_current_page(self, expected_screen_name: str = "", max_recent_posts: int = 10, scroll_view: bool = False) -> dict:
        """現在開いているプロフィール画面から自己紹介・表示名・直近ポスト（最大10件・必要に応じ自然なスクロール閲覧付き）を一括抽出する"""
        clean_target = normalize_screen_name(expected_screen_name)
        key = clean_target.lower()
        snap = {
            "profile_info": "",
            "recent_posts": [],
            "display_name": "",
            "unavailable_reason": "",
            "latest_tweet_url": "",
            "latest_tweet_text": "",
            "latest_media_info": "",
            "latest_quoted_text": "",
            "_max_attempted": int(max_recent_posts or 0),
        }
        try:
            page = self.ensure_page()
            cur_url = (page.url or "").split("?")[0].split("#")[0].rstrip("/")
            if "/status/" in cur_url:
                return snap
            if key:
                tail = cur_url.rsplit("/", 1)[-1].lstrip("@").lower()
                if tail != key and page.locator('div[data-testid="UserDescription"]').count() == 0:
                    return snap
            snap["profile_info"] = self.extract_profile_info_from_current_page(clean_target)
            snap["display_name"] = self.get_profile_display_name(clean_target)
            if max_recent_posts > 0:
                merged_posts = []
                seen_keys = set()

                def _merge_pass(pass_data: dict) -> int:
                    added_cnt = 0
                    if not snap["latest_tweet_url"] and pass_data.get("first_orig_url"):
                        snap["latest_tweet_url"] = pass_data["first_orig_url"]
                    if not snap["latest_tweet_text"] and pass_data.get("first_orig_text"):
                        snap["latest_tweet_text"] = pass_data["first_orig_text"]
                    if not snap["latest_media_info"] and pass_data.get("first_orig_media"):
                        snap["latest_media_info"] = pass_data["first_orig_media"]
                    if not snap["latest_quoted_text"] and pass_data.get("first_orig_quoted"):
                        snap["latest_quoted_text"] = pass_data["first_orig_quoted"]
                    for item in (pass_data.get("posts") or []):
                        p_key = str(item.get("key") or item.get("line") or "").strip()
                        p_line = str(item.get("line") or "").strip()
                        if not p_line or p_key in seen_keys:
                            continue
                        seen_keys.add(p_key)
                        merged_posts.append(p_line)
                        added_cnt += 1
                        if len(merged_posts) >= max_recent_posts:
                            break
                    return added_cnt

                pass1 = self._collect_visible_profile_tweets(page, clean_target, max_recent_posts=max_recent_posts)
                _merge_pass(pass1)

                # プロフィールタイムラインを人間らしく少しスクロールして最大10件まで読む
                if scroll_view and not self.detect_rate_limit_warning(page):
                    did_scroll = False
                    empty_scrolls = 0
                    max_scroll_tries = 5 if max_recent_posts > 4 else 2
                    for _scroll_try in range(max_scroll_tries):
                        if len(merged_posts) >= max_recent_posts and snap["latest_tweet_text"]:
                            break
                        try:
                            delta_y = random.randint(520, 820)
                            page.mouse.wheel(0, delta_y)
                            did_scroll = True
                            time.sleep(random.uniform(0.75, 1.35))
                            pass_next = self._collect_visible_profile_tweets(page, clean_target, max_recent_posts=max_recent_posts)
                            added_n = _merge_pass(pass_next)
                            if added_n <= 0:
                                empty_scrolls += 1
                                if empty_scrolls >= 2:
                                    break
                            else:
                                empty_scrolls = 0
                        except Exception:
                            break
                    if did_scroll:
                        try:
                            page.evaluate("window.scrollTo({top: 0, behavior: 'smooth'})")
                            time.sleep(random.uniform(0.35, 0.7))
                        except Exception:
                            pass

                snap["recent_posts"] = merged_posts[:max_recent_posts]
                if snap["latest_media_info"]:
                    self.last_fetched_media_info = snap["latest_media_info"]

            if key and (snap["profile_info"] or snap["recent_posts"] or snap["display_name"]):
                self._profile_snapshot_cache[key] = dict(snap)
                if snap["profile_info"]:
                    self._profile_info_cache[key] = snap["profile_info"]
            return snap
        except Exception:
            return snap

    def get_profile_snapshot(
        self,
        target_screen_name: str = "",
        allow_navigate: bool = False,
        max_recent_posts: int = 10,
        scroll_view: bool = True,
    ) -> dict:
        """
        対象ユーザーのプロフィール情報＋直近ポスト（最大10件・自然な閲覧スクロール付き）をキャッシュまたはプロフィール画面から取得する。
        返り値: {"profile_info": str, "recent_posts": list[str], "display_name": str, "unavailable_reason": str, "latest_tweet_url": str, "latest_tweet_text": str, ...}
        """
        clean_target = normalize_screen_name(target_screen_name)
        key = clean_target.lower()
        empty = {
            "profile_info": "",
            "recent_posts": [],
            "display_name": "",
            "unavailable_reason": "",
            "latest_tweet_url": "",
            "latest_tweet_text": "",
            "latest_media_info": "",
            "latest_quoted_text": "",
        }
        if not key:
            return empty
        cached = self._profile_snapshot_cache.get(key)
        if cached and (
            cached.get("unavailable_reason")
            or (len(cached.get("recent_posts") or []) >= max(1, max_recent_posts))
            or (
                int(cached.get("_max_attempted") or 0) >= int(max_recent_posts or 0)
                and (cached.get("profile_info") or cached.get("recent_posts"))
            )
            or (max_recent_posts <= 0 and cached.get("profile_info"))
        ):
            return dict(cached)

        cur_snap = self.extract_profile_snapshot_from_current_page(
            clean_target,
            max_recent_posts=max_recent_posts,
            scroll_view=scroll_view,
        )
        if (
            cur_snap.get("profile_info")
            and (max_recent_posts <= 0 or len(cur_snap.get("recent_posts") or []) >= max(1, min(3, max_recent_posts)))
        ) or len(cur_snap.get("recent_posts") or []) >= max(1, max_recent_posts):
            return cur_snap

        if not allow_navigate:
            if not cur_snap.get("profile_info") and self._profile_info_cache.get(key):
                cur_snap["profile_info"] = self._profile_info_cache[key]
            return cur_snap

        try:
            self.activate_window()
            self.wait_for_profile_ready(clean_target, timeout=14.0)
            unavail = getattr(self, "last_unavailable_reason", "") or ""
            if unavail:
                res = dict(empty)
                res["unavailable_reason"] = unavail
                self._profile_snapshot_cache[key] = dict(res)
                return res
            page = self.ensure_page()
            if max_recent_posts > 0:
                t0 = time.time()
                while time.time() - t0 < 3.0:
                    try:
                        if page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').count() > 0:
                            break
                        if page.locator('div[data-testid="emptyState"]').count() > 0:
                            break
                    except Exception:
                        break
                    time.sleep(0.35)
            return self.extract_profile_snapshot_from_current_page(
                clean_target,
                max_recent_posts=max_recent_posts,
                scroll_view=scroll_view,
            )
        except Exception:
            return cur_snap

    def send_direct_message(self, target_screen_name: str, message_text: str, passcode: str = "") -> tuple[str, str]:
        """
        指定ユーザーへのDM送信 (暗号化DMパスコード自動解除・全文章完全入力対応)
        戻り値: (STATUS, DETAIL)
        STATUS: 'SUCCESS' | 'DM_REJECTED' | 'LOCKED_ACCOUNT' | 'FAILED'
        """
        page = self.ensure_page()
        self.activate_window()
        clean_target = normalize_screen_name(target_screen_name)
        rl_pre = self.detect_rate_limit_warning(page)
        if rl_pre:
            return "RATE_LIMITED", rl_pre
        
        # 0. プロフィールの描画完了を待機 (ラグ対策: ボタンが完全に表示されるまで待機)
        self.wait_for_profile_ready(clean_target, timeout=20.0)
        rl_wait = self.detect_rate_limit_warning(page)
        if rl_wait:
            return "RATE_LIMITED", rl_wait
        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            print(f"   🚫 @{clean_target} は利用不可のためDMスキップ ({unavail})")
            return "SUSPENDED", unavail

        # 0.5 人間らしいプロフ閲覧ワンクッション（営業一直線回避・文字数に応じた読む時間）
        self.browse_profile_like_human(clean_target, context_kind="profile")

        # テンプレート変数 ({name}, {名前}, {アカウント名}, {full_name}, {表示名}, {id}) の自動解決 (IDではなく実際のアカウント名に置換)
        if any(tag in message_text for tag in ["{name}", "{名前}", "{アカウント名}", "{full_name}", "{表示名}", "{id}", "{mention}"]):
            profile_display_name = self.get_profile_display_name(clean_target)
            if profile_display_name:
                print(f"   👤 [アカウント名解決] プロフィール画面より表示名「{profile_display_name}」を検出・適用しました (ID: @{clean_target})")
            message_text = format_template_message(message_text, profile_display_name, clean_target, preserve_unresolved=False)

        # 1. 鍵アカウント（非公開アカウント）のチェック
        locked_indicator = page.locator('svg[data-testid="icon-lock"]')
        is_locked = locked_indicator.count() > 0

        # DMドロワーが画面下部に展開されている場合は折りたたむ（予期せぬポップアップ画面防止）
        try:
            drawer = page.locator('div[data-testid="DMDrawer"]')
            if drawer.count() > 0:
                collapse_btn = drawer.locator('[data-testid="dmDrawerCloseButton"], [aria-label*="折りたたむ"], [aria-label*="閉じる"], [aria-label*="最小化"], [aria-label*="Collapse"]').first
                if collapse_btn.count() > 0 and collapse_btn.is_visible():
                    collapse_btn.click()
                    time.sleep(0.3)
        except Exception:
            pass

        # 2. DMボタンの検出（React描画ラグを考慮し最大14秒間ポーリング待機）
        print("   🔍 プロフィールヘッダーからDMボタンを探索中（React描画待機）...")
        dm_selectors = [
            'button[data-testid="sendDMFromProfile"]',
            '[data-testid="sendDMFromProfile"]',
            'button[aria-label*="メッセージを送信"]',
            'button[aria-label*="ダイレクトメッセージ"]',
            'button[aria-label*="メッセージ"]',
            'button[aria-label*="Message"]',
            'button[aria-label*="Direct message"]',
            'a[href*="/messages/"][role="button"]',
            'a[href*="/messages/"]'
        ]

        dm_button = None
        start_find = time.time()
        while time.time() - start_find < 14.0:
            for sel in dm_selectors:
                loc = page.locator(sel)
                if loc.count() > 0:
                    for idx in range(loc.count()):
                        candidate = loc.nth(idx)
                        try:
                            if candidate.is_visible():
                                dm_button = candidate
                                break
                        except Exception:
                            pass
                if dm_button:
                    break
            if dm_button:
                break

            # 3点リーダーメニュー（その他）の中に格納されている場合の検出 (幅の狭い画面対応)
            if time.time() - start_find > 4.0:
                user_actions = page.locator('button[data-testid="userActions"], button[aria-label*="その他のアクション"], button[aria-label*="More"]')
                if user_actions.count() > 0 and user_actions.first.is_visible():
                    try:
                        user_actions.first.click()
                        time.sleep(0.5)
                        menu_dm = page.locator('[role="menuitem"]:has-text("メッセージ"), [role="menuitem"]:has-text("Direct Message")')
                        if menu_dm.count() > 0 and menu_dm.first.is_visible():
                            dm_button = menu_dm.first
                            print("   ✨ 3点メニュー内にDMボタンを検出しました。")
                            break
                        else:
                            page.keyboard.press("Escape")
                            time.sleep(0.3)
                    except Exception:
                        pass

            time.sleep(0.4)

        if not dm_button:
            unavail_after = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
            if unavail_after:
                return "SUSPENDED", unavail_after
            if is_locked:
                print("   🚫 鍵アカウント（非公開）のためDMボタンが存在しません。")
                return "DM_REJECTED", "鍵アカウント（非公開アカウント）"
            # フォローボタンが存在するか確認（プロフィール自体はロードされているか）
            has_follow_btn = page.locator('button[data-testid$="-follow"], button[data-testid$="-unfollow"], button[role="button"]:has-text("フォロー")').count() > 0
            if has_follow_btn:
                print("   🚫 DMボタンが存在しません（相互フォロー外からのDM拒否設定 または 認証限定）")
                return "DM_REJECTED", "DMボタン非表示 (受信拒否または鍵アカウント)"
            else:
                print("   🚫 ユーザープロフィールまたはDMボタンの取得に失敗しました。")
                return "DM_REJECTED", "プロフィール未取得またはDM非対応"

        # 3. 人間らしいベジェ曲線でDMボタンへマウス移動＆クリック
        try:
            dm_button.scroll_into_view_if_needed(timeout=2000)
        except Exception:
            pass
        time.sleep(0.3)

        box = dm_button.bounding_box()
        if box:
            target_x = box["x"] + box["width"] / 2
            target_y = box["y"] + box["height"] / 2
            self.bezier_mouse_move(target_x, target_y)
            time.sleep(random.uniform(0.2, 0.4))
            page.mouse.click(target_x, target_y)
        else:
            dm_button.click(force=True)

        print("   🖱️ DMボタンをクリックしました。")

        def check_and_dismiss_rejection_dialog() -> tuple[bool, str]:
            """レート制限警告・送信不可画面・認証限定・DM拒否ダイアログ・受信トレイ閉鎖の高速検知＆自動閉鎖"""
            try:
                # 0. レート制限 / 操作制限 / HTTP 429 警告を最優先で分離検知
                rl_hit = self.detect_rate_limit_warning(page)
                if rl_hit:
                    return True, f"RATE_LIMITED:{rl_hit}"

                def _click_visible_dismiss(loc) -> bool:
                    try:
                        cnt = loc.count()
                        for bi in range(min(cnt, 6)):
                            btn = loc.nth(bi)
                            try:
                                if btn.is_visible():
                                    btn.click(force=True)
                                    return True
                            except Exception:
                                pass
                    except Exception:
                        pass
                    return False

                # 0.5. XChat「この会話は現在読み取り専用モードです」の即座検知（改行・空白除去でも照合）
                try:
                    body_text = page.locator("body").inner_text()
                except Exception:
                    body_text = ""
                body_compact = re.sub(r"\s+", "", body_text or "")

                def _has_any_marker(keywords) -> bool:
                    return any((k in body_text) or (re.sub(r"\s+", "", k) in body_compact) for k in keywords)

                def _has_visible_modal_dialog() -> bool:
                    try:
                        dlgs = page.locator('div[role="dialog"], div[aria-modal="true"], [data-testid="sheetDialog"], [data-testid="confirmationSheetDialog"]')
                        for di in range(min(dlgs.count(), 4)):
                            if dlgs.nth(di).is_visible():
                                return True
                    except Exception:
                        pass
                    return False

                if _has_any_marker((
                    "この会話は現在読み取り専用モードです",
                    "読み取り専用モードです",
                    "read-only mode",
                    "currently in read-only",
                )):
                    print("   🚫 XChat読み取り専用モード（送信不可）を検知しました。待機なしで次へ進みます。", flush=True)
                    return True, "DM読み取り専用モード (送信不可)"

                # 1. 受信トレイ閉鎖 (Xナンバー要求) 特化検知 (相手側設定・XChat下部インライン表示含む)
                closed_inbox_keywords = [
                    "受信トレイは閉じられています",
                    "受信トレイは閉じられて",
                    "受信トレイが閉じられています",
                    "受信トレイが閉じられて",
                    "相手のXナンバー",
                    "Xナンバーを使用する",
                    "Xナンバーが分かっている場合は",
                    "相手のXナンバーが分かっている場合は、メッセージを送信できます",
                    "inbox is closed",
                    "know their x number",
                ]
                has_closed_inbox = _has_any_marker(closed_inbox_keywords)

                if has_closed_inbox:
                    print("   ⚠️ 受信トレイ閉鎖画面（相手のXナンバー要求）を検知しました。待機なしで次へ進みます。", flush=True)
                    try:
                        dismiss_loc = page.locator('button:has-text("今はしない"), [role="button"]:has-text("今はしない"), span:has-text("今はしない"), button:has-text("いいえ"), [role="button"]:has-text("いいえ"), [data-testid="confirmationSheetCancel"], text="今はしない"')
                        if _click_visible_dismiss(dismiss_loc):
                            print("   👉 モーダルの「今はしない」をクリックしてダイアログを閉じました。", flush=True)
                            time.sleep(0.3)
                        elif _has_visible_modal_dialog():
                            page.keyboard.press("Escape")
                    except Exception:
                        if _has_visible_modal_dialog():
                            page.keyboard.press("Escape")
                    return True, "受信トレイ閉鎖 (相手のXナンバー要求)"

                # 1.5. 認証必須 / Plusにアップグレード DM制限モーダル検知（「いいえ」をクリックして閉じる）
                has_verified_dm_modal = (
                    _has_any_marker((
                        "ダイレクトメッセージリクエストを送信できるのは、認証済みユーザーのみ",
                        "メッセージリクエストを送信できるのは、認証済みユーザーのみ",
                    ))
                    or (
                        _has_any_marker(("Plusにアップグレード",))
                        and _has_any_marker(("認証を受けて", "ダイレクトメッセージ", "メッセージを送信"))
                    )
                )

                if has_verified_dm_modal:
                    print("   ⚠️ 認証限定DMモーダル（認証済みユーザーのみ / Plusにアップグレード）を検知しました。", flush=True)
                    try:
                        no_btn = page.locator('button:has-text("いいえ"), [role="button"]:has-text("いいえ"), span:has-text("いいえ"), button:has-text("今はしない"), [role="button"]:has-text("今はしない"), span:has-text("今はしない"), [data-testid="confirmationSheetCancel"], [aria-label="閉じる"], [aria-label="Close"]')
                        if _click_visible_dismiss(no_btn):
                            print("   👉 モーダルの「いいえ」をクリックしてダイアログを閉じました。", flush=True)
                            time.sleep(0.3)
                        elif _has_visible_modal_dialog():
                            page.keyboard.press("Escape")
                    except Exception:
                        if _has_visible_modal_dialog():
                            page.keyboard.press("Escape")
                    return True, "認証限定DM (認証済みユーザーのみ/Plusにアップグレード)"

                # 2. その他の各種相手側送信不可・拒否ダイアログ
                rej_dialogs = page.locator('div[role="dialog"], div[aria-modal="true"], [data-testid="sheetDialog"], [data-testid="confirmationSheetDialog"], [data-testid="toast"]')
                if rej_dialogs.count() > 0:
                    for di in range(min(rej_dialogs.count(), 3)):
                        d = rej_dialogs.nth(di)
                        try:
                            if d.is_visible():
                                d_text = d.inner_text()
                                d_compact = re.sub(r"\s+", "", d_text or "")
                                for kw in [
                                    "フォローされていないユーザーにダイレクトメッセージリクエストを送信できるのは、認証済みユーザーのみ",
                                    "ダイレクトメッセージリクエストを送信できるのは、認証済みユーザーのみ",
                                    "認証済みユーザーのみがこのアカウントにダイレクトメッセージを送信できます",
                                    "認証済みユーザーのみがこのアカウントにメッセージリクエストを送信できます",
                                    "このアカウントにメッセージリクエストを送信できるのは、認証済みユーザーのみです",
                                    "メッセージリクエストを送信するには、認証を受けるか、Premiumに登録してください",
                                    "メッセージリクエストを送信するにはPremiumに登録してください",
                                    "認証済みユーザーのみ",
                                    "Plusにアップグレード",
                                    "Only verified users",
                                    "Premiumに登録",
                                    "プレミアムに登録",
                                    "Subscribe to Premium",
                                    "X Premium",
                                    "メッセージを送信できません",
                                    "ダイレクトメッセージを送信できません",
                                    "このユーザーにはダイレクトメッセージを送信できません",
                                    "このアカウントにはダイレクトメッセージを送信できません",
                                    "このアカウントにはDMを送信できません",
                                    "このユーザーにメッセージを送信できません",
                                    "You cannot message this user",
                                    "You can't message this account",
                                    "Direct Messages are closed",
                                    "このアカウントはメッセージを受け取っていません",
                                    "メッセージの受信を制限",
                                    "リクエストを送信できません",
                                    "ブロックされています",
                                ]:
                                    if kw in d_text or re.sub(r"\s+", "", kw) in d_compact:
                                        print(f"   🚫 送信不可ダイアログ（{kw}）を検知しました。", flush=True)
                                        try:
                                            d_close = d.locator('button:has-text("いいえ"), [role="button"]:has-text("いいえ"), span:has-text("いいえ"), button:has-text("今はしない"), [role="button"]:has-text("今はしない"), span:has-text("今はしない"), button:has-text("閉じる"), button:has-text("キャンセル"), button:has-text("OK"), button:has-text("Not now"), [aria-label="閉じる"], [aria-label="Close"], [data-testid="app-bar-close"]')
                                            if _click_visible_dismiss(d_close):
                                                pass
                                            else:
                                                page.keyboard.press("Escape")
                                            time.sleep(0.3)
                                        except Exception:
                                            page.keyboard.press("Escape")
                                        return True, f"送信不可ダイアログ検知 ({kw})"
                        except Exception:
                            pass
            except Exception:
                pass
            return False, ""

        # 4. DM画面（XChat / 従来DM / ドロワー / モーダル）の高速検出 & 未表示時のみ待機→再読み込み
        composer_selectors = [
            'div[data-testid="dmComposerTextInput"]',
            'textarea[data-testid="dmComposerTextInput"]',
            'div[role="textbox"][data-testid="dmComposerTextInput"]',
            'div[data-testid="DMDrawer"] div[role="textbox"]',
            'div[data-testid="DMDrawer"] textarea',
            'div[role="dialog"] div[role="textbox"]',
            'div[role="dialog"] textarea',
            'div[data-testid="messageEntry"] div[role="textbox"]',
            'div[data-testid="messageEntry"] textarea',
            'textarea[placeholder*="暗号化されていないメッセージ"]',
            'div[aria-label*="暗号化されていないメッセージ"]',
            'input[placeholder*="暗号化されていないメッセージ"]',
            'input[aria-label*="暗号化されていないメッセージ"]',
            'div[aria-label*="新しいメッセージを入力"]',
            'div[aria-label*="メッセージを入力"]',
            'div[aria-label*="メッセージを作成"]',
            'div[role="textbox"][aria-label*="メッセージ"]',
            'div[aria-label*="Start a new message"]',
            'div[aria-label*="Direct message text"]',
            'textarea[placeholder*="メッセージ"]',
            'textarea[placeholder*="Message" i]',
            'textarea[aria-label*="メッセージ"]',
            'textarea[aria-label*="Message" i]',
            'aside[aria-label*="メッセージ"] div[role="textbox"]',
            'aside[aria-label*="メッセージ"] textarea',
        ]

        def _is_valid_dm_composer_el(cand) -> bool:
            try:
                if not cand.is_visible():
                    return False
                return bool(
                    cand.evaluate(
                        """(node) => {
                            if (!node) return false;
                            const tag = (node.tagName || '').toLowerCase();
                            const style = window.getComputedStyle(node);
                            if (!style || style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') return false;
                            const rect = node.getBoundingClientRect();
                            if (!rect || rect.width < 80 || rect.height < 14) return false;
                            if (node.disabled || node.getAttribute('disabled') !== null || node.getAttribute('aria-disabled') === 'true' || node.readOnly) return false;

                            // ページ全体が送信不可(受信トレイ閉鎖/読み取り専用)状態なら絶対に入力欄として認めない
                            const rootText = ((document.body && (document.body.innerText || document.body.textContent)) || '').replace(/\\s+/g, '');
                            if (
                                rootText.includes('受信トレイは閉じられて') ||
                                rootText.includes('受信トレイが閉じられて') ||
                                rootText.includes('相手のXナンバーが分かっている場合') ||
                                rootText.includes('この会話は現在読み取り専用モードです') ||
                                rootText.includes('読み取り専用モードです')
                            ) {
                                return false;
                            }

                            const ownMeta = [
                                node.getAttribute('data-testid') || '',
                                node.getAttribute('aria-label') || '',
                                node.getAttribute('placeholder') || '',
                                node.getAttribute('name') || '',
                                node.getAttribute('type') || ''
                            ].join(' ').toLowerCase();
                            if (/(search|検索|filter|絞り込|lookup)/i.test(ownMeta)) return false;

                            const inModalOrDrawer = !!node.closest('div[data-testid="DMDrawer"], div[role="dialog"], aside[aria-label*="メッセージ"], aside[aria-label*="Message" i]');
                            const testId = (node.getAttribute('data-testid') || '').toLowerCase();
                            const isStrictExplicitTestId = testId === 'dmcomposertextinput';

                            // <input> は原則検索欄として除外し、DM明示属性かつ検索でない場合のみ許容
                            if (tag === 'input') {
                                const inpType = (node.getAttribute('type') || 'text').toLowerCase();
                                if (inpType !== 'text' && inpType !== '') return false;
                                const hasDmHint = isStrictExplicitTestId || /(暗号化されていないメッセージ|メッセージを入力|新しいメッセージ|メッセージを作成|direct message|send a message)/i.test(ownMeta);
                                if (!hasDmHint && !inModalOrDrawer) return false;
                            }

                            const ancSearch = node.closest('nav, header, [data-testid*="search" i], [role="search"], form[role="search"], [aria-label*="検索"], [aria-label*="Search" i]');
                            if (ancSearch) return false;

                            // XChat左カラム上部などの「🔍 検索」プレースホルダ（兄弟span等）を持つラッパーを確実に除外
                            let p = node.parentElement;
                            for (let depth = 0; depth < 4 && p; depth += 1) {
                                const pr = p.getBoundingClientRect ? p.getBoundingClientRect() : null;
                                const pMeta = [
                                    p.getAttribute('data-testid') || '',
                                    p.getAttribute('aria-label') || '',
                                    p.getAttribute('role') || ''
                                ].join(' ').toLowerCase();
                                if (/(search|検索|filter|絞り込)/i.test(pMeta)) return false;
                                if (pr && pr.height <= 140) {
                                    const pTxt = (p.innerText || '').trim();
                                    if (pTxt.length > 0 && pTxt.length <= 40 && /(^|\\s)(検索|チャットを検索|メッセージを検索|Search|Search Direct Messages|Search people)(\\s|$)/i.test(pTxt)) {
                                        return false;
                                    }
                                }
                                p = p.parentElement;
                            }

                            if (!inModalOrDrawer && !isStrictExplicitTestId) {
                                // 画面上部の検索バー帯域は除外（通常DMコンポーザは画面下部にある）
                                if (rect.top < Math.max(260, window.innerHeight * 0.36)) return false;
                                // XChat分割ペインの左サイドバー/チャット一覧側（検索窓など）を除外
                                const curPath = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
                                const isSplitChat = curPath.includes('/chat') || curPath.includes('/messages');
                                if (isSplitChat && window.innerWidth >= 600 && rect.left < window.innerWidth * 0.34) return false;
                            }
                            return true;
                        }"""
                    )
                )
            except Exception:
                return False

        def _resolve_exact_editable_locator(cand):
            """ラッパーdivを掴んだ場合でも内部の実際の入力要素(textarea / input / contenteditable)へ解決して返す"""
            return self._resolve_editable_locator(page, cand)

        def _find_visible_dm_composer():
            for c_sel in composer_selectors:
                try:
                    c_loc = page.locator(c_sel)
                    cnt = c_loc.count()
                    if cnt > 0:
                        for ci in range(cnt):
                            c_cand = c_loc.nth(ci)
                            if _is_valid_dm_composer_el(c_cand):
                                resolved = _resolve_exact_editable_locator(c_cand)
                                if _is_valid_dm_composer_el(resolved):
                                    return resolved
                                return c_cand
                except Exception:
                    pass
            # /messages や /chat (XChat) 遷移済みまたはDMコンテナ表示済み時の汎用テキスト欄チェック
            try:
                cur_u = (page.url or "").lower()
                in_dm_route = ("/messages" in cur_u) or ("/chat" in cur_u)
                has_dm_container = in_dm_route or (
                    page.locator('div[data-testid="DMDrawer"], div[role="dialog"], [data-testid="messageEntry"], aside[aria-label*="メッセージ"], aside[aria-label*="Message" i]').count() > 0
                )
                if has_dm_container:
                    gen_loc = page.locator(
                        'div[role="textbox"]:not([data-testid*="Search"]):not([aria-label*="検索"]):not([placeholder*="検索"]), '
                        'textarea:not([data-testid*="Search"]):not([aria-label*="検索"]):not([placeholder*="検索"]), '
                        '[contenteditable="true"]:not([data-testid*="Search"]):not([aria-label*="検索"]), '
                        '[contenteditable="plaintext-only"]:not([data-testid*="Search"]):not([aria-label*="検索"]), '
                        'input[placeholder*="暗号化されていないメッセージ"], input[aria-label*="暗号化されていないメッセージ"], '
                        'input[placeholder*="メッセージ"]:not([placeholder*="検索"]), input[aria-label*="メッセージ"]:not([aria-label*="検索"])'
                    )
                    for gi in range(min(gen_loc.count(), 6)):
                        g_cand = gen_loc.nth(gi)
                        if _is_valid_dm_composer_el(g_cand):
                            resolved = _resolve_exact_editable_locator(g_cand)
                            if _is_valid_dm_composer_el(resolved):
                                return resolved
                            return g_cand

                    # XChat特有のShadow/無印editable要素を含めたランキング探索フォールバック
                    try:
                        picked = bool(
                            page.evaluate(
                                """() => {
                                    document.querySelectorAll('[data-xauto-dm-target]').forEach((el) => el.removeAttribute('data-xauto-dm-target'));
                                    const rootText = ((document.body && (document.body.innerText || document.body.textContent)) || '').replace(/\\s+/g, '');
                                    if (
                                        rootText.includes('受信トレイは閉じられて') ||
                                        rootText.includes('受信トレイが閉じられて') ||
                                        rootText.includes('相手のXナンバーが分かっている場合') ||
                                        rootText.includes('この会話は現在読み取り専用モードです') ||
                                        rootText.includes('読み取り専用モードです')
                                    ) {
                                        return false;
                                    }
                                    const curPath = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
                                    const isSplitChat = curPath.includes('/chat') || curPath.includes('/messages');
                                    const candidates = [];
                                    const rawEls = document.querySelectorAll('textarea, input, [contenteditable], [role="textbox"]');
                                    for (const el of rawEls) {
                                        const tag = (el.tagName || '').toLowerCase();
                                        const isEditable = (tag === 'textarea')
                                            || (tag === 'input' && !['button','submit','reset','checkbox','radio','file','hidden','image','search'].includes((el.getAttribute('type') || 'text').toLowerCase()))
                                            || !!el.isContentEditable;
                                        if (!isEditable) continue;
                                        if (el.disabled || el.getAttribute('disabled') !== null || el.getAttribute('aria-disabled') === 'true' || el.readOnly) continue;
                                        const st = window.getComputedStyle(el);
                                        if (!st || st.display === 'none' || st.visibility === 'hidden' || st.opacity === '0') continue;
                                        const r = el.getBoundingClientRect();
                                        if (!r || r.width < 80 || r.height < 14 || r.height > 280) continue;
                                        const meta = [
                                            el.getAttribute('data-testid') || '',
                                            el.getAttribute('aria-label') || '',
                                            el.getAttribute('placeholder') || '',
                                            el.getAttribute('name') || '',
                                            el.getAttribute('type') || ''
                                        ].join(' ').toLowerCase();
                                        if (/(search|検索|filter|絞り込|lookup|gif|emoji|絵文字)/i.test(meta)) continue;
                                        if (el.closest('nav, header, [data-testid*="search" i], [role="search"], form[role="search"], [aria-label*="検索"], [aria-label*="Search" i]')) continue;
                                        let badParent = false;
                                        let p = el.parentElement;
                                        let hintText = meta;
                                        for (let d = 0; d < 4 && p; d += 1) {
                                            const pm = [p.getAttribute('data-testid') || '', p.getAttribute('aria-label') || '', p.getAttribute('role') || ''].join(' ').toLowerCase();
                                            if (/(search|検索|filter|絞り込)/i.test(pm)) { badParent = true; break; }
                                            const pr = p.getBoundingClientRect ? p.getBoundingClientRect() : null;
                                            if (pr && pr.height <= 140) {
                                                const pt = (p.innerText || '').trim();
                                                if (pt.length > 0 && pt.length <= 40 && /(^|\\s)(検索|チャットを検索|メッセージを検索|Search|Search Direct Messages|Search people)(\\s|$)/i.test(pt)) {
                                                    badParent = true;
                                                    break;
                                                }
                                                hintText += ' ' + pt.toLowerCase();
                                            }
                                            p = p.parentElement;
                                        }
                                        if (badParent) continue;
                                        const inDrawer = !!el.closest('div[data-testid="DMDrawer"], div[role="dialog"], aside[aria-label*="メッセージ"]');
                                        const tid = (el.getAttribute('data-testid') || '').toLowerCase();
                                        if (!inDrawer && tid !== 'dmcomposertextinput') {
                                            if (r.top < Math.max(260, window.innerHeight * 0.36)) continue;
                                            if (isSplitChat && window.innerWidth >= 600 && r.left < window.innerWidth * 0.34) continue;
                                        }
                                        let score = 0;
                                        if (tid === 'dmcomposertextinput') score += 100;
                                        if (inDrawer) score += 60;
                                        if (/(暗号化されていないメッセージ|メッセージを入力|新しいメッセージ|メッセージを作成|direct message|send a message)/i.test(hintText)) score += 50;
                                        if (r.top >= window.innerHeight * 0.5) score += 30;
                                        if (r.left >= window.innerWidth * 0.34) score += 20;
                                        candidates.push({ el, score, top: r.top });
                                    }
                                    if (!candidates.length) return false;
                                    candidates.sort((a, b) => (b.score - a.score) || (b.top - a.top));
                                    candidates[0].el.setAttribute('data-xauto-dm-target', '1');
                                    return true;
                                }"""
                            )
                        )
                        if picked:
                            stamped = page.locator('[data-xauto-dm-target="1"]')
                            if stamped.count() > 0:
                                return stamped.first
                    except Exception:
                        pass
            except Exception:
                pass
            return None

        def _is_empty_unsendable_chat_pane() -> bool:
            """XChat(/i/chat等)が開いているが、入力欄・次へ・パスコード等がなく「プロフィールを表示」のみの送信不可画面か判定"""
            try:
                cur_u = (page.url or "").lower()
                if "/chat" not in cur_u and "/messages" not in cur_u:
                    return False
                if self.is_passcode_prompt_active():
                    return False
                has_action_btn = page.locator(
                    '[data-testid="nextButton"], [role="button"]:has-text("次へ"), button:has-text("次へ"), '
                    '[data-testid="startConversationButton"], button:has-text("会話を開始"), '
                    'button:has-text("チャットを開始"), button:has-text("メッセージを作成")'
                ).count() > 0
                if has_action_btn:
                    return False
                has_prof_card = page.locator('button:has-text("プロフィールを表示"), [role="button"]:has-text("プロフィールを表示"), a:has-text("プロフィールを表示"), button:has-text("View profile"), a:has-text("View profile")').count() > 0
                if has_prof_card:
                    return True
            except Exception:
                pass
            return False

        def _is_dm_ui_open() -> bool:
            if _find_visible_dm_composer() is not None:
                return True
            try:
                cur_u = (page.url or "").lower()
                if "/messages" in cur_u or "/chat" in cur_u:
                    return True
                if page.locator('div[data-testid="DMDrawer"], div[role="dialog"], [data-testid="messageEntry"], [data-testid="dmComposerSendButton"], aside[aria-label*="メッセージ"], aside[aria-label*="Message" i]').count() > 0:
                    return True
                if self.is_passcode_prompt_active():
                    return True
            except Exception:
                pass
            return False

        # クリック直後に即チェック：XChat右ペイン描画の遅延による誤判定を防ぐため少し待機しつつ確認
        time.sleep(0.8)
        is_rej_now, rej_msg_now = check_and_dismiss_rejection_dialog()
        if is_rej_now:
            if rej_msg_now.startswith("RATE_LIMITED:"):
                return "RATE_LIMITED", rej_msg_now.split(":", 1)[1].strip()
            is_closed_inbox = "受信トレイ閉鎖" in rej_msg_now or "Xナンバー" in rej_msg_now
            status_code = "INBOX_CLOSED" if is_closed_inbox else "DM_REJECTED"
            print(f"   ⏩ [スキップ実行] {rej_msg_now} のため、送信カウントに含めず次のターゲットへ進みます。", flush=True)
            return status_code, rej_msg_now

        composer = _find_visible_dm_composer()
        if composer:
            # XChat切り替え直後の場合、右ペイン下部の「受信トレイは閉じられています」が数百ミリ秒遅れて出ることがあるため再確認
            time.sleep(0.5)
            is_rej_settle, rej_msg_settle = check_and_dismiss_rejection_dialog()
            if is_rej_settle:
                if rej_msg_settle.startswith("RATE_LIMITED:"):
                    return "RATE_LIMITED", rej_msg_settle.split(":", 1)[1].strip()
                is_closed_settle = "受信トレイ閉鎖" in rej_msg_settle or "Xナンバー" in rej_msg_settle
                status_code = "INBOX_CLOSED" if is_closed_settle else "DM_REJECTED"
                print(f"   ⏩ [スキップ実行] {rej_msg_settle} のため、送信カウントに含めず次のターゲットへ進みます。", flush=True)
                return status_code, rej_msg_settle
            if not _is_valid_dm_composer_el(composer):
                composer = None

        if composer:
            print("   ✨ DMチャット画面（入力欄）の展開を確認しました。", flush=True)
        else:
            print("   ⏳ DM画面が開いていないため表示を待機しています（最大30秒）...", flush=True)
            start_wait = time.time()
            timeout = 30.0
            passcode_handled = False
            has_retried_click = False
            has_reloaded_for_dm = False
            empty_pane_since = None

            while time.time() - start_wait < timeout:
                # 0. DM拒否 / 送信不可ダイアログの高速検知＆スキップ
                is_rej, rej_msg = check_and_dismiss_rejection_dialog()
                if is_rej:
                    if rej_msg.startswith("RATE_LIMITED:"):
                        return "RATE_LIMITED", rej_msg.split(":", 1)[1].strip()
                    is_closed_inbox = "受信トレイ閉鎖" in rej_msg or "Xナンバー" in rej_msg
                    status_code = "INBOX_CLOSED" if is_closed_inbox else "DM_REJECTED"
                    print(f"   ⏩ [スキップ実行] {rej_msg} のため、送信カウントに含めず次のターゲットへ進みます。", flush=True)
                    return status_code, rej_msg

                # 1. DMテキスト入力欄 (composer) の存在チェック (最優先)
                composer = _find_visible_dm_composer()
                if composer:
                    print("   ✨ 【表示完了】DMチャット画面（入力欄）の展開を確認しました！（待機完了）", flush=True)
                    time.sleep(0.5)
                    break

                # 1.5. XChatで入力欄が出ない空ペイン（「プロフィールを表示」のみ・入力欄なし）が続いた場合は即スキップ
                if _is_empty_unsendable_chat_pane():
                    if empty_pane_since is None:
                        empty_pane_since = time.time()
                    elif time.time() - empty_pane_since >= 2.0:
                        print("   ⏩ [チャット入力欄なし検知] XChat画面にメッセージ入力欄が表示されない（受信制限・送信不可状態）ため、待機せず次のターゲットへ進みます。", flush=True)
                        return "INBOX_CLOSED", "DMチャット入力欄なし (送信不可画面)"
                else:
                    empty_pane_since = None

                # 2. 「新しいメッセージを送信」画面の「次へ」ボタン自動進行
                try:
                    next_btns = page.locator('[data-testid="nextButton"], [role="button"]:has-text("次へ"), button:has-text("次へ"), [role="button"]:has-text("Next"), button:has-text("Next")')
                    if next_btns.count() > 0:
                        for ni in range(next_btns.count()):
                            nb = next_btns.nth(ni)
                            if nb.is_visible() and nb.is_enabled() and nb.get_attribute("aria-disabled") != "true":
                                print("   ➡️ 「新しいメッセージ」画面を検知。「次へ」をクリックして会話へ進みます...", flush=True)
                                nb.click()
                                time.sleep(1.5)
                                break
                except Exception:
                    pass

                # 3. 会話開始 / チャット開始 / 同意ダイアログの自動同意
                try:
                    start_btns = page.locator('[data-testid="startConversationButton"], button:has-text("会話を開始"), [role="button"]:has-text("会話を開始"), button:has-text("チャットを開始"), [role="button"]:has-text("チャットを開始"), button:has-text("メッセージを作成")')
                    if start_btns.count() > 0 and start_btns.first.is_visible():
                        print("   💬 「会話を開始」をクリックします...", flush=True)
                        start_btns.first.click()
                        time.sleep(1.5)

                    agree_btn = page.locator('button:has-text("同意して続ける"), [role="button"]:has-text("同意して続ける"), button:has-text("リクエストを送信"), [role="button"]:has-text("リクエストを送信"), button:has-text("OK"), button:has-text("確認"), button:has-text("続ける")')
                    if agree_btn.count() > 0 and agree_btn.first.is_visible():
                        agree_btn.first.click()
                        time.sleep(1.2)
                except Exception:
                    pass

                # 4. 暗号化DMパスコード / PIN入力要求の自動検知＆入力
                if self.is_passcode_prompt_active():
                    effective_passcode = passcode or self.current_passcode
                    effective_account = self.current_account_id or clean_target
                    unlocked = self.handle_passcode_prompt(passcode=effective_passcode, account_id=effective_account, context_label="暗号化DMロック解除")
                    if unlocked:
                        passcode_handled = True
                        print("   ⏳ パスコード解除完了を確認。DM入力欄の描画を待機しています...", flush=True)
                        time.sleep(2.0)
                        if "/chat/pin" in page.url or "/pin/recovery" in page.url:
                            try:
                                import urllib.parse
                                qs = urllib.parse.parse_qs(urllib.parse.urlparse(page.url).query)
                                if "from" in qs and qs["from"]:
                                    redirect_path = qs["from"][0]
                                    full_dest = f"https://x.com{redirect_path}" if redirect_path.startswith("/") else redirect_path
                                    print(f"   🚀 パスコード解除後、対象のDM会話画面へ遷移します: {full_dest}", flush=True)
                                    page.goto(full_dest, wait_until="domcontentloaded")
                                    time.sleep(2.5)
                            except Exception:
                                pass
                    else:
                        print("   🚫 暗号化パスコードが未解除のため、このターゲットのDM送信を安全にスキップします。", flush=True)
                        try:
                            page.goto(f"https://x.com/{clean_target}", wait_until="domcontentloaded")
                            time.sleep(1.5)
                        except Exception:
                            pass
                        return "DM_REJECTED", "パスコード未解除 (暗号化DMロック)"

                # 5. DM UI自体が全く開いていない場合のみ再クリック、それでも表示されない場合はページ再読み込み
                elapsed = time.time() - start_wait
                if elapsed > 6.0 and not has_retried_click and not passcode_handled and not _is_dm_ui_open():
                    has_retried_click = True
                    print("   🔄 DM画面がまだ開かないため、DMボタンをもう一度クリックします...", flush=True)
                    try:
                        dm_button.click(force=True)
                    except Exception:
                        pass
                    time.sleep(1.2)
                elif elapsed > 14.0 and not has_reloaded_for_dm and not passcode_handled:
                    has_reloaded_for_dm = True
                    print("   🔄 DM画面がまだ表示されないため、ページを再読み込み（リロード）して再確認します...", flush=True)
                    try:
                        cur_u = (page.url or "").lower()
                        page.reload(timeout=25000, wait_until="domcontentloaded")
                        time.sleep(1.8)
                        if "/messages" not in cur_u and "/chat" not in cur_u:
                            self.wait_for_profile_ready(clean_target, timeout=15.0)
                            for sel in dm_selectors:
                                loc = page.locator(sel)
                                if loc.count() > 0:
                                    for idx in range(loc.count()):
                                        cand_btn = loc.nth(idx)
                                        try:
                                            if cand_btn.is_visible():
                                                cand_btn.click(force=True)
                                                break
                                        except Exception:
                                            pass
                                    break
                            time.sleep(1.5)
                    except Exception as rel_err:
                        print(f"   ⚠️ DM画面再読み込み通知: {rel_err}", flush=True)

                time.sleep(0.4)

        if not composer or not _is_valid_dm_composer_el(composer):
            composer = _find_visible_dm_composer()

        if not composer or not _is_valid_dm_composer_el(composer):
            is_rej_end, rej_msg_end = check_and_dismiss_rejection_dialog()
            if is_rej_end:
                if rej_msg_end.startswith("RATE_LIMITED:"):
                    return "RATE_LIMITED", rej_msg_end.split(":", 1)[1].strip()
                is_closed_end = "受信トレイ閉鎖" in rej_msg_end or "Xナンバー" in rej_msg_end
                return ("INBOX_CLOSED" if is_closed_end else "DM_REJECTED"), rej_msg_end
            print("   🚫 DMテキスト入力欄が表示されません (DM拒否設定 または 読み込みタイムアウト)。")
            try:
                close_btn = page.locator('button[aria-label="閉じる"], button[aria-label="Close"], [data-testid="app-bar-close"]')
                if close_btn.count() > 0 and close_btn.first.is_visible():
                    close_btn.first.click()
                else:
                    page.keyboard.press("Escape")
            except Exception:
                pass
            return "DM_REJECTED", "入力エリア非活性 (DM拒否またはタイムアウト)"

        # 送信直前の最終チェック（待機抜け後に受信トレイ閉鎖等の遅れ表示がないか必ず確認）
        is_rej_pre, rej_msg_pre = check_and_dismiss_rejection_dialog()
        if is_rej_pre:
            if rej_msg_pre.startswith("RATE_LIMITED:"):
                return "RATE_LIMITED", rej_msg_pre.split(":", 1)[1].strip()
            is_closed_pre = "受信トレイ閉鎖" in rej_msg_pre or "Xナンバー" in rej_msg_pre
            status_code = "INBOX_CLOSED" if is_closed_pre else "DM_REJECTED"
            print(f"   ⏩ [スキップ実行] {rej_msg_pre} のため、送信カウントに含めず次のターゲットへ進みます。", flush=True)
            return status_code, rej_msg_pre

        if not _is_valid_dm_composer_el(composer):
            print("   🚫 入力欄が送信可能なチャット入力欄ではないため、検索欄等への誤入力を防ぐため中断します。", flush=True)
            return "DM_REJECTED", "DM入力欄検証失敗 (誤入力防止中断)"

        # 8. Xウィンドウをアクティブ化＆入力エリアをクリックして人間らしい1文字ずつのタイピング入力
        self.activate_window(force=True)
        try:
            c_box = composer.bounding_box(timeout=4000)
        except Exception:
            c_box = None
        if c_box:
            click_x = c_box["x"] + max(20.0, min(c_box["width"] * 0.5, c_box["width"] - 20.0))
            click_y = c_box["y"] + c_box["height"] / 2
            self.bezier_mouse_move(click_x, click_y)
            page.mouse.click(click_x, click_y)
            time.sleep(0.3)
        else:
            try:
                composer.click(timeout=4000)
                time.sleep(0.35)
            except Exception:
                is_rej_clk, rej_msg_clk = check_and_dismiss_rejection_dialog()
                if is_rej_clk:
                    is_closed_clk = "受信トレイ閉鎖" in rej_msg_clk or "Xナンバー" in rej_msg_clk
                    return ("INBOX_CLOSED" if is_closed_clk else "DM_REJECTED"), rej_msg_clk
                return "DM_REJECTED", "DM入力欄の操作不可 (送信不可画面)"

        is_rej_type, rej_msg_type = check_and_dismiss_rejection_dialog()
        if is_rej_type:
            if rej_msg_type.startswith("RATE_LIMITED:"):
                return "RATE_LIMITED", rej_msg_type.split(":", 1)[1].strip()
            is_closed_type = "受信トレイ閉鎖" in rej_msg_type or "Xナンバー" in rej_msg_type
            return ("INBOX_CLOSED" if is_closed_type else "DM_REJECTED"), rej_msg_type

        if not _is_valid_dm_composer_el(composer):
            return "DM_REJECTED", "DM入力欄検証失敗 (タイピング直前中断)"

        # 送信直前にも念のためテンプレート変数が残っていれば最終展開
        if any(tag in message_text for tag in ["{name}", "{名前}", "{アカウント名}", "{full_name}", "{表示名}"]):
            p_name = self.get_profile_display_name(clean_target)
            message_text = format_template_message(message_text, p_name, clean_target, preserve_unresolved=False)

        print("   ⌨️ 人間らしいタイピングでDM本文を1文字ずつ入力中...")
        typed_ok = self.human_type(composer, message_text, verify_focus=True)
        if not typed_ok:
            is_rej_fail, rej_msg_fail = check_and_dismiss_rejection_dialog()
            if is_rej_fail:
                if rej_msg_fail.startswith("RATE_LIMITED:"):
                    return "RATE_LIMITED", rej_msg_fail.split(":", 1)[1].strip()
                is_closed_fail = "受信トレイ閉鎖" in rej_msg_fail or "Xナンバー" in rej_msg_fail
                return ("INBOX_CLOSED" if is_closed_fail else "DM_REJECTED"), rej_msg_fail
            print("   🚫 入力欄へのフォーカス維持に失敗したため、ページ遷移/検索欄誤入力を防ぐため中断します。", flush=True)
            return "DM_REJECTED", "DM入力欄フォーカス喪失 (誤入力防止中断)"
        time.sleep(random.uniform(1.0, 1.8))

        # 9. 送信ボタン (data-testid="dmComposerSendButton") の検出＆クリック
        send_btn = page.locator('[data-testid="dmComposerSendButton"], button[aria-label*="送信"], [role="button"][aria-label*="送信"], [aria-label="Send message"], [aria-label="Send"], button:has-text("送信")')
        sent = False
        if send_btn.count() > 0:
            for s_idx in range(send_btn.count()):
                sb = send_btn.nth(s_idx)
                try:
                    if sb.is_visible() and sb.is_enabled() and sb.get_attribute("aria-disabled") != "true":
                        s_box = sb.bounding_box()
                        if s_box:
                            self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                            time.sleep(random.uniform(0.3, 0.6))
                            page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                        else:
                            sb.click()
                        time.sleep(random.uniform(2.0, 3.5))
                        sent = True
                        break
                except Exception:
                    pass
        if not sent:
            if not _is_valid_dm_composer_el(composer):
                is_rej_ent, rej_msg_ent = check_and_dismiss_rejection_dialog()
                if is_rej_ent:
                    is_closed_ent = "受信トレイ閉鎖" in rej_msg_ent or "Xナンバー" in rej_msg_ent
                    return ("INBOX_CLOSED" if is_closed_ent else "DM_REJECTED"), rej_msg_ent
                return "DM_REJECTED", "送信ボタン不在かつ入力欄無効 (送信中断)"
            try:
                composer_focused = bool(
                    composer.evaluate(
                        """(node) => {
                            const ae = document.activeElement;
                            return !!(node && ae && ae !== document.body && ae !== document.documentElement && (ae === node || node.contains(ae) || ae.contains(node)));
                        }"""
                    )
                )
            except Exception:
                composer_focused = False
            if not composer_focused:
                print("   🚫 送信ボタンが見当たらず入力欄フォーカスも外れているため、Enter誤爆を防ぐため送信を中断します。", flush=True)
                return "DM_REJECTED", "送信ボタン不在・フォーカス喪失 (送信中断)"
            print("   送信ボタンが見当たらない、または非活性のためEnterキーでの送信を試みます...")
            page.keyboard.press("Enter")
            time.sleep(2)

        rl_after_dm = self.detect_rate_limit_warning(page)
        if rl_after_dm:
            return "RATE_LIMITED", rl_after_dm

        # 10. 送信完了後、「新しいメッセージを送信」画面やDMドロワーのポップアップを確実に閉じる/折りたたむ（スクリーンショット125145画面の消去）
        try:
            close_targets = page.locator('div[role="dialog"] [data-testid="app-bar-close"], div[role="dialog"] button[aria-label="閉じる"], div[role="dialog"] button[aria-label="Close"], [data-testid="DMDrawer"] [data-testid="dmDrawerCloseButton"], [data-testid="DMDrawer"] [aria-label*="折りたたむ"], [data-testid="DMDrawer"] [aria-label*="閉じる"]')
            if close_targets.count() > 0 and close_targets.first.is_visible():
                close_targets.first.click()
                time.sleep(0.5)
        except Exception:
            pass

        rl_final_dm = self.detect_rate_limit_warning(page)
        if rl_final_dm:
            return "RATE_LIMITED", rl_final_dm

        return "SUCCESS", "送信完了"

    def _find_tweet_on_status_page(self, tweet_url: str):
        """ステータス詳細URLへアクセスし、対象ツイートのarticle要素を取得"""
        page = self.ensure_page()
        self.last_unavailable_reason = ""
        try:
            current_url = page.url.lower().split("?")[0].rstrip("/")
            clean_dest = tweet_url.lower().split("?")[0].rstrip("/")
            if current_url != clean_dest:
                page.goto(tweet_url, timeout=35000, wait_until="domcontentloaded")
                time.sleep(random.uniform(2.0, 3.0))

            # ツイート要素の描画待機 (最大12秒)
            tweet_articles = page.locator('article[data-testid="tweet"]')
            start_w = time.time()
            while time.time() - start_w < 12.0:
                if tweet_articles.count() > 0:
                    try:
                        if tweet_articles.first.is_visible():
                            break
                    except Exception:
                        pass
                unavail = self._detect_unavailable_account_reason(page)
                if unavail:
                    self.last_unavailable_reason = unavail
                    print(f"   🚫 ステータス画面で利用不可アカウント検知: {unavail}")
                    return None
                time.sleep(0.4)

            # 12秒待っても見つからず、かつエラー画面が出ている場合のみページ内再試行
            if tweet_articles.count() == 0 and self.check_error_screen(page):
                self.recover_if_stuck(tweet_url, "ツイート詳細画面エラー")
                page = self.ensure_page()
                tweet_articles = page.locator('article[data-testid="tweet"]')

            if tweet_articles.count() == 0:
                unavail = self._detect_unavailable_account_reason(page)
                if unavail:
                    self.last_unavailable_reason = unavail
                return None

            status_id = tweet_url.split("/status/")[-1].split("?")[0].split("/")[0]
            if status_id:
                for idx in range(min(tweet_articles.count(), 5)):
                    cand = tweet_articles.nth(idx)
                    try:
                        if cand.locator(f'a[href*="/status/{status_id}"]').count() > 0:
                            return cand
                    except Exception:
                        pass

            return tweet_articles.first
        except Exception as e:
            print(f"   ⚠️ ステータス画面取得エラー: {e}")
            return None

    def _inspect_tweet_article(self, tweet_el, expected_author: str = "") -> dict:
        """
        ツイートarticle要素を解析して以下を判定:
        - is_ad: 広告・プロモーションか
        - is_repost: 他人のリポスト（リツイート）か
        - is_reply: 誰かへの返信（「返信先 / Replying to」表示、または本文冒頭が @ユーザーID）か
        - reason: スキップ理由（"AD" / "REPOST" / "REPLY" / ""）
        - tweet_text: 取得した本文
        - quoted_text: 引用ポスト本文（引用リポストの場合）
        """
        info = {"is_ad": False, "is_repost": False, "is_reply": False, "reason": "", "tweet_text": "", "media_summary": "", "quoted_text": ""}
        try:
            res = tweet_el.evaluate("""(el, expAuthor) => {
                const socialEl = el.querySelector('[data-testid="socialContext"]');
                const socialText = socialEl ? (socialEl.innerText || '').trim() : '';
                const socialLower = socialText.toLowerCase();

                // 1. 広告・プロモーション判定（日本語/英語UIのバッジ表記揺れ・矢印SVGアイコンも含めて確実に検出）
                const adEl = Array.from(el.querySelectorAll('span, div[dir="ltr"]')).find(sp => {
                    if (sp.closest('[data-testid="tweetText"], [data-testid="User-Name"], [data-testid="card.wrapper"]')) return false;
                    const t = (sp.innerText || '').trim().replace(/\s+/g, ' ');
                    if (!t || t.length > 40) return false;
                    return /^(?:広告|プロモーション(?:中)?|Ad|Promoted(?:\s+by\b.*)?|Sponsored(?:\s+by\b.*)?)$/i.test(t);
                });
                const hasAdIcon = Boolean(el.querySelector('path[d^="M19.498"], a[href*="/i/ads"], a[href*="business.x.com"]'));
                const isAd = Boolean(adEl) || hasAdIcon || /広告|プロモーション|Promoted|Sponsored/i.test(socialText);

                // 2. リポスト判定 (socialContext または プロフィール主と投稿者ID不一致)
                let isRepost = false;
                if (socialText && (
                    socialText.includes('リポスト') ||
                    socialText.includes('リツイート') ||
                    socialLower.includes('reposted') ||
                    socialLower.includes('retweeted')
                )) {
                    isRepost = true;
                }

                if (!isRepost && expAuthor) {
                    const userBox = el.querySelector('[data-testid="User-Name"]');
                    if (userBox) {
                        const handles = Array.from(userBox.querySelectorAll('a[role="link"]'))
                            .map(a => (a.getAttribute('href') || '').trim())
                            .filter(h => h.startsWith('/') && !h.startsWith('/i/') && !h.includes('/status/'))
                            .map(h => h.replace(/^\\/+/, '').split('/')[0].split('?')[0].toLowerCase())
                            .filter(Boolean);
                        if (handles.length > 0 && !handles.includes(expAuthor.toLowerCase())) {
                            isRepost = true;
                        }
                    }
                }

                // 3. 本文＆引用元本文取得
                const ttNodes = Array.from(el.querySelectorAll('div[data-testid="tweetText"]'));
                const ttEl = ttNodes.length > 0 ? ttNodes[0] : null;
                const tweetText = ttEl ? (ttEl.innerText || '').trim() : '';
                let quotedText = '';
                if (ttNodes.length > 1) {
                    const qBody = (ttNodes[1].innerText || '').trim();
                    if (qBody && qBody !== tweetText) {
                        let qAuthor = '';
                        const qCard = ttNodes[1].closest('div[role="link"], div[tabindex="0"]');
                        if (qCard) {
                            const qUserEl = qCard.querySelector('[data-testid="User-Name"]');
                            if (qUserEl) {
                                qAuthor = (qUserEl.innerText || '').trim().split('\\n').slice(0, 2).join(' ').replace(/\\s+/g, ' ');
                            }
                        }
                        quotedText = (qAuthor ? `[${qAuthor}] ` : '') + qBody.slice(0, 260);
                    }
                }

                // 4. リプライ（「返信先 / Replying to」または冒頭 @ユーザーID）判定
                let isReply = false;
                if (tweetText && /^@[A-Za-z0-9_]{1,15}(?:[^A-Za-z0-9_]|$)/.test(tweetText.trim())) {
                    isReply = true;
                }
                if (!isReply) {
                    const divs = el.querySelectorAll('div');
                    for (const d of divs) {
                        if (d.closest('[data-testid="tweetText"]') || d.closest('[data-testid="User-Name"]') || d.closest('[data-testid="card.wrapper"]')) {
                            continue;
                        }
                        const linkAnc = d.closest('div[role="link"]');
                        if (linkAnc && linkAnc.querySelector('[data-testid="tweetText"]')) {
                            continue;
                        }
                        const dt = (d.innerText || '').trim();
                        if (!dt || dt.length > 160) continue;
                        if (/^(返信先[:：]?|Replying to)\\s*@?/i.test(dt)) {
                            isReply = true;
                            break;
                        }
                    }
                }

                // 5. 添付情報（画像・動画・リンクカード）簡易取得
                let mediaParts = [];
                const photos = Array.from(el.querySelectorAll('[data-testid="tweetPhoto"] img'));
                if (photos.length > 0) {
                    const alts = photos
                        .map(im => (im.getAttribute('alt') || '').trim())
                        .filter(a => a && a !== '画像' && a !== 'Image');
                    mediaParts.push(alts.length > 0 ? `画像${photos.length}枚(${alts.slice(0, 2).join(' / ').slice(0, 60)})` : `画像${photos.length}枚`);
                }
                if (el.querySelector('[data-testid="videoPlayer"], video')) {
                    mediaParts.push('動画あり');
                }
                const cardEl = el.querySelector('[data-testid="card.wrapper"]');
                if (cardEl) {
                    const cardTxt = (cardEl.innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 60);
                    mediaParts.push(cardTxt ? `リンクカード(${cardTxt})` : 'リンクカード');
                }
                const mediaSummary = mediaParts.join(' / ');

                return { isAd, isRepost, isReply, tweetText, mediaSummary, quotedText };
            }""", expected_author or "")

            if isinstance(res, dict):
                info["is_ad"] = bool(res.get("isAd"))
                info["is_repost"] = bool(res.get("isRepost"))
                info["is_reply"] = bool(res.get("isReply"))
                info["tweet_text"] = str(res.get("tweetText") or "").strip()
                info["media_summary"] = str(res.get("mediaSummary") or "").strip()
                info["quoted_text"] = str(res.get("quotedText") or "").strip()
                if info["is_ad"]:
                    info["reason"] = "AD"
                elif info["is_repost"]:
                    info["reason"] = "REPOST"
                elif info["is_reply"]:
                    info["reason"] = "REPLY"
        except Exception:
            pass
        return info

    def _find_first_original_tweet_on_profile(self, page: Page, clean_target: str, max_scan: int = 8):
        """
        プロフィールタイムラインから「リポスト」「誰かへの返信」「広告」を除外し、
        本人の最初の通常ポスト（オリジナル投稿）を探す
        """
        for scroll_pass in range(2):
            tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
            if tweet_articles.count() == 0:
                tweet_articles = page.locator('article[data-testid="tweet"]')
            total = tweet_articles.count()
            limit = min(total, max_scan)
            for idx in range(limit):
                cand = tweet_articles.nth(idx)
                info = self._inspect_tweet_article(cand, expected_author=clean_target)
                if info["is_ad"] or info["is_repost"] or info["is_reply"]:
                    continue
                return cand, info
            if scroll_pass == 0 and total > 0:
                try:
                    page.mouse.wheel(0, 750)
                    time.sleep(1.2)
                except Exception:
                    break
        return None, None

    def get_tweet_context_from_url(self, tweet_url: str) -> dict:
        """
        指定したツイートURLのステータス画面から、以下を辞書で取得:
        - tweet_text: 対象ツイート自身の本文
        - parent_tweet_text: 会話元（親ポスト）の本文（リプライの場合）
        - is_reply: リプライかどうか
        - media_info: 添付画像/動画/カード要約
        - quoted_text: 引用元ポスト本文
        """
        ctx = {"tweet_text": "", "parent_tweet_text": "", "is_reply": False, "media_info": "", "quoted_text": ""}
        if not tweet_url or "/status/" not in tweet_url:
            return ctx
        try:
            page = self.ensure_page()
            target_tweet = self._find_tweet_on_status_page(tweet_url)
            if target_tweet is None:
                return ctx

            status_id = tweet_url.split("/status/")[-1].split("?")[0].split("/")[0]
            tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
            if tweet_articles.count() == 0:
                tweet_articles = page.locator('article[data-testid="tweet"]')

            def _locate_target_idx() -> int:
                cnt = tweet_articles.count()
                if status_id:
                    for idx in range(min(cnt, 8)):
                        cand = tweet_articles.nth(idx)
                        try:
                            if cand.locator(f'a[href*="/status/{status_id}"] time').count() > 0:
                                return idx
                        except Exception:
                            pass
                    for idx in range(min(cnt, 8)):
                        cand = tweet_articles.nth(idx)
                        try:
                            if cand.locator(f'a[href*="/status/{status_id}"]').count() > 0:
                                return idx
                        except Exception:
                            pass
                return 0

            target_idx = _locate_target_idx()
            if tweet_articles.count() > target_idx:
                focal = tweet_articles.nth(target_idx)
                focal_info = self._inspect_tweet_article(focal)
                ctx["tweet_text"] = focal_info.get("tweet_text", "")
                ctx["is_reply"] = bool(focal_info.get("is_reply"))
                ctx["media_info"] = focal_info.get("media_summary", "")
                ctx["quoted_text"] = focal_info.get("quoted_text", "")
                self.last_fetched_media_info = ctx["media_info"]

                # 対象が画面最上部に位置していて親ポストが上に隠れている場合、少し上へスクロールして再確認
                if target_idx == 0 and ctx["is_reply"]:
                    try:
                        page.mouse.wheel(0, -500)
                        time.sleep(0.8)
                        target_idx = _locate_target_idx()
                    except Exception:
                        pass

                if target_idx > 0:
                    ctx["is_reply"] = True
                    # 対象ポストの直上（会話元・親ポスト）から本文を取得
                    for p_idx in range(target_idx - 1, -1, -1):
                        p_el = tweet_articles.nth(p_idx)
                        try:
                            p_txt_el = p_el.locator('div[data-testid="tweetText"]')
                            if p_txt_el.count() > 0:
                                p_txt = p_txt_el.first.inner_text().strip()
                                if p_txt:
                                    ctx["parent_tweet_text"] = p_txt
                                    break
                        except Exception:
                            continue

            if not ctx["tweet_text"] and target_tweet:
                try:
                    text_el = target_tweet.locator('div[data-testid="tweetText"]')
                    if text_el.count() > 0:
                        ctx["tweet_text"] = text_el.first.inner_text().strip()
                except Exception:
                    pass
        except Exception as e:
            print(f"   ⚠️ ツイート文脈取得例外: {e}")
        return ctx

    def get_tweet_text_from_url(self, tweet_url: str) -> str:
        """指定したツイートURLにアクセスして投稿本文テキストを取得"""
        ctx = self.get_tweet_context_from_url(tweet_url)
        if ctx.get("tweet_text"):
            return ctx["tweet_text"]
        try:
            page = self.ensure_page()
            all_texts = page.locator('div[data-testid="tweetText"]')
            if all_texts.count() > 0:
                return all_texts.first.inner_text().strip()
        except Exception as e:
            print(f"   ⚠️ ツイートテキスト取得例外: {e}")
        return ""

    def get_latest_tweet_info(self, target_screen_name: str) -> tuple[str, str]:
        """対象ユーザーのプロフィールから通常ポスト（リプライ・リポスト除外）の最新 (tweet_url, tweet_text) を取得しつつ、直近複数ツイート・プロフ情報もキャッシュ"""
        clean_target = normalize_screen_name(target_screen_name)
        self.last_fetched_media_info = ""
        if not clean_target:
            return "", ""
        try:
            snap = self.get_profile_snapshot(clean_target, allow_navigate=True, max_recent_posts=10, scroll_view=True)
            if isinstance(snap, dict):
                if snap.get("unavailable_reason") or self.last_unavailable_reason:
                    return "", ""
                s_url = str(snap.get("latest_tweet_url") or "").strip()
                s_txt = str(snap.get("latest_tweet_text") or "").strip()
                if s_txt:
                    self.last_fetched_media_info = str(snap.get("latest_media_info") or "").strip()
                    return s_url, s_txt

            page = self.ensure_page()
            tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
            if tweet_articles.count() == 0:
                tweet_articles = page.locator('article[data-testid="tweet"]')
            if tweet_articles.count() > 0:
                orig_tweet, info = self._find_first_original_tweet_on_profile(page, clean_target, max_scan=8)
                if orig_tweet is None:
                    print(f"   ⏩ @{clean_target} のプロフィール上部に通常ポストが見つかりませんでした（リプライ・リポスト除外）")
                    return "", ""
                t_text = (info or {}).get("tweet_text", "")
                self.last_fetched_media_info = str((info or {}).get("media_summary") or "").strip()
                if not t_text:
                    try:
                        tel = orig_tweet.locator('div[data-testid="tweetText"]')
                        if tel.count() > 0:
                            t_text = tel.first.inner_text().strip()
                    except Exception:
                        pass
                t_url = self._extract_tweet_url_from_article(orig_tweet)
                return t_url, t_text
        except Exception as e:
            print(f"   ⚠️ 最新ツイート情報取得例外: {e}")
        return "", ""

    def _extract_tweet_url_from_article(self, tweet_el) -> str:
        """article要素から正規化したツイートURL (https://x.com/.../status/...) を抽出"""
        if tweet_el is None:
            return ""
        try:
            time_els = tweet_el.locator('time')
            if time_els.count() > 0:
                pa = time_els.first.locator('xpath=ancestor::a[contains(@href, "/status/")]')
                if pa.count() > 0:
                    th = pa.first.get_attribute("href")
                    if th and "/status/" in th:
                        clean_th = th.split("?")[0].split("#")[0]
                        return f"https://x.com{clean_th}" if clean_th.startswith("/") else clean_th
        except Exception:
            pass
        try:
            links = tweet_el.locator('a[href*="/status/"]')
            for idx in range(min(links.count(), 6)):
                href = links.nth(idx).get_attribute("href") or ""
                if "/status/" in href and "/analytics" not in href and "/photo/" not in href:
                    clean_th = href.split("?")[0].split("#")[0]
                    return f"https://x.com{clean_th}" if clean_th.startswith("/") else clean_th
        except Exception:
            pass
        return ""

    def send_reply(self, target_screen_name: str, reply_text: str, tweet_url: str = "") -> tuple[str, str]:
        """
        指定ポストまたは指定ユーザーの最新ポストへリプライ送信
        - ★ ユーザー要件対応: tweet_url が指定されている場合、取得したツイートへ直接アクセスしてリプライ
        - tweet_url が未指定または失敗時: プロフィール画面の最新ポストにリプライ (フォールバック)
        戻り値: (STATUS, DETAIL)
        STATUS: 'SUCCESS' | 'NO_POSTS' | 'LOCKED_ACCOUNT' | 'FAILED'
        """
        page = self.ensure_page()
        self.activate_window(force=True)
        self.last_acted_tweet_url = ""
        self.last_created_post_url = ""
        clean_target = normalize_screen_name(target_screen_name)
        rl_pre = self.detect_rate_limit_warning(page)
        if rl_pre:
            return "RATE_LIMITED", rl_pre
        if not clean_target and not tweet_url:
            return "FAILED", "ターゲット情報不正"

        # テンプレート変数の自動解決
        if any(tag in reply_text for tag in ["{name}", "{名前}", "{アカウント名}", "{full_name}", "{表示名}", "{id}", "{mention}"]):
            disp = self.get_profile_display_name(clean_target) if clean_target else ""
            reply_text = format_template_message(reply_text, disp, clean_target)

        # -------------------------------------------------------------
        # A. 取得したツイートURLが指定されている場合: そのツイートへ直接リプライ
        # -------------------------------------------------------------
        if tweet_url and "/status/" in tweet_url:
            print(f"💬 取得ツイートへのリプライ処理: {tweet_url}")
            target_tweet = self._find_tweet_on_status_page(tweet_url)
            rl_mid = self.detect_rate_limit_warning(page)
            if rl_mid:
                return "RATE_LIMITED", rl_mid
            if target_tweet:
                self.browse_profile_like_human(clean_target, context_kind="tweet", target_tweet=target_tweet)
                self.last_acted_tweet_url = self._extract_tweet_url_from_article(target_tweet) or tweet_url.split("?")[0].split("#")[0]
                reply_btn = target_tweet.locator('button[data-testid="reply"]')
                inline_reply = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')

                if reply_btn.count() > 0 and reply_btn.first.is_visible():
                    r_box = reply_btn.first.bounding_box()
                    if r_box:
                        self.bezier_mouse_move(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
                        time.sleep(0.4)
                        page.mouse.click(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
                    else:
                        reply_btn.first.click()
                    time.sleep(random.uniform(1.5, 2.5))
                elif inline_reply.count() > 0 and inline_reply.first.is_visible():
                    inline_reply.first.click()
                    time.sleep(0.5)

                composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')
                try:
                    composer.first.wait_for(timeout=6000)
                except Exception:
                    pass

                if composer.count() > 0 and composer.first.is_visible():
                    print("   ⌨️ 人間らしいタイピングで取得ツイートへリプライ文面を入力中...")
                    typed_ok, resolved_composer = self._prepare_and_type_into_composer(
                        page, composer.first, reply_text, action_label="取得ツイートリプライ"
                    )
                    if not typed_ok:
                        rl_comp = self.detect_rate_limit_warning(page)
                        if rl_comp:
                            return "RATE_LIMITED", rl_comp
                        print("   🚫 リプライ入力欄へのフォーカス維持/DOM反映に失敗したため、ページ遷移/検索欄誤入力を防ぐため中断します。", flush=True)
                        return "FAILED", "リプライ入力欄フォーカス/反映失敗 (誤爆防止中断)"
                    time.sleep(random.uniform(0.9, 1.7))

                    cur_u_pre = str(getattr(page, "url", "") or "").lower()
                    if "/explore" in cur_u_pre or cur_u_pre.split("?")[0].rstrip("/").endswith("/search"):
                        return "FAILED", "リプライ送信前に検索画面へ遷移したため中断"

                    send_btn = page.locator('button[data-testid="tweetButton"], button[data-testid="tweetButtonInline"]')
                    if send_btn.count() > 0 and send_btn.first.is_visible() and send_btn.first.is_enabled():
                        s_box = send_btn.first.bounding_box()
                        if s_box:
                            self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                            time.sleep(random.uniform(0.35, 0.7))
                            page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                        else:
                            send_btn.first.click()
                        self._capture_created_post_url_after_submit(
                            page,
                            target_url=self.last_acted_tweet_url or tweet_url,
                            sent_text=reply_text,
                            wait_sec=random.uniform(2.5, 4.0),
                        )
                        rl_post = self.detect_rate_limit_warning(page)
                        if rl_post:
                            return "RATE_LIMITED", rl_post
                        return "SUCCESS", "取得ツイートにリプライ完了"
                    elif self._is_composer_still_focused(resolved_composer):
                        page.keyboard.press("Control+Enter")
                        self._capture_created_post_url_after_submit(
                            page,
                            target_url=self.last_acted_tweet_url or tweet_url,
                            sent_text=reply_text,
                            wait_sec=2.8,
                        )
                        rl_post = self.detect_rate_limit_warning(page)
                        if rl_post:
                            return "RATE_LIMITED", rl_post
                        return "SUCCESS", "取得ツイートにリプライ完了"
                    else:
                        rl_comp2 = self.detect_rate_limit_warning(page)
                        if rl_comp2:
                            return "RATE_LIMITED", rl_comp2
                        return "FAILED", "リプライ送信ボタン非活性・入力欄フォーカス喪失"
                else:
                    rl_comp = self.detect_rate_limit_warning(page)
                    if rl_comp:
                        return "RATE_LIMITED", rl_comp
                    print("   ⚠️ 取得ツイートのリプライ入力欄起動に失敗しました。")
            else:
                if self.last_unavailable_reason:
                    return "SUSPENDED", self.last_unavailable_reason
                print("   ⚠️ 取得ツイートが見つかりませんでした。")
            print("   👉 プロフィール画面からの最新ツイートリプライへフォールバックします...")

        # -------------------------------------------------------------
        # B. tweet_url 未指定、または取得ツイートへのアクセス失敗時: プロフィール最新ポストへ
        # -------------------------------------------------------------
        profile_url = f"https://x.com/{clean_target}"
        print(f"💬 プロフィール最新ポストへのリプライ処理 (フォールバック): {profile_url}")

        # 0. プロフィールの描画完了を待機 (ラグ対策)
        self.wait_for_profile_ready(clean_target, timeout=20.0)
        rl_fb = self.detect_rate_limit_warning(page)
        if rl_fb:
            return "RATE_LIMITED", rl_fb
        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            return "SUSPENDED", unavail
        self.browse_profile_like_human(clean_target, context_kind="profile")

        # 鍵垢チェック
        if page.locator('svg[data-testid="icon-lock"]').count() > 0 and page.locator('button[data-testid$="-follow"]').count() > 0:
            print("   🔒 非公開（鍵アカウント）かつ未フォローのためリプライできません。")
            return "LOCKED_ACCOUNT", "鍵アカウント"

        # タイムライン上の最新ツイート (article) の出現を待機 (最大12秒)
        print("   ⏳ タイムラインから最新ポストの描画を待機中...")
        tweet_articles = page.locator('article[data-testid="tweet"]')
        start_wait_rep = time.time()
        while time.time() - start_wait_rep < 12.0:
            if tweet_articles.count() > 0:
                try:
                    if tweet_articles.first.is_visible():
                        break
                except Exception:
                    pass
            elapsed = time.time() - start_wait_rep
            if elapsed > 3.0 and elapsed < 3.8:
                try:
                    page.mouse.wheel(0, 350)
                except Exception:
                    pass
            time.sleep(0.4)

        if tweet_articles.count() == 0:
            print("   ⚠️ ポストが見つかりません。")
            return "NO_POSTS", "ポストなし"

        first_tweet, _ = self._find_first_original_tweet_on_profile(page, clean_target, max_scan=8)
        if first_tweet is None:
            print("   ⏩ 通常ポスト（リプライ・リポスト除外後）が見つからないためスキップします。")
            return "NO_POSTS", "通常ポストなし（リプライ・リポストのみ）"
        self.last_acted_tweet_url = self._extract_tweet_url_from_article(first_tweet) or ""
        reply_btn = first_tweet.locator('button[data-testid="reply"]')
        if reply_btn.count() == 0:
            print("   ⚠️ リプライボタンが見つかりません（返信制限の可能性）。")
            return "FAILED", "リプライ不可設定"

        r_box = reply_btn.first.bounding_box()
        if r_box:
            self.bezier_mouse_move(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
            time.sleep(0.4)
            page.mouse.click(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
        else:
            reply_btn.first.click()

        time.sleep(random.uniform(1.5, 2.5))

        # リプライ入力ダイアログ
        composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')
        try:
            composer.first.wait_for(timeout=6000)
        except Exception:
            rl_comp2 = self.detect_rate_limit_warning(page)
            if rl_comp2:
                return "RATE_LIMITED", rl_comp2
            print("   ⚠️ リプライ入力欄の起動に失敗しました。")
            return "FAILED", "入力欄起動失敗"

        print("   ⌨️ 人間らしいタイピングでリプライ文面を入力中...")
        typed_ok2, resolved_composer2 = self._prepare_and_type_into_composer(
            page, composer.first, reply_text, action_label="リプライ"
        )
        if not typed_ok2:
            rl_comp3 = self.detect_rate_limit_warning(page)
            if rl_comp3:
                return "RATE_LIMITED", rl_comp3
            print("   🚫 リプライ入力欄へのフォーカス維持/DOM反映に失敗したため、ページ遷移/検索欄誤入力を防ぐため中断します。", flush=True)
            return "FAILED", "リプライ入力欄フォーカス/反映失敗 (誤爆防止中断)"
        time.sleep(random.uniform(0.9, 1.7))

        cur_u_pre2 = str(getattr(page, "url", "") or "").lower()
        if "/explore" in cur_u_pre2 or cur_u_pre2.split("?")[0].rstrip("/").endswith("/search"):
            return "FAILED", "リプライ送信前に検索画面へ遷移したため中断"

        # 送信ボタン (tweetButton または tweetButtonInline)
        send_btn = page.locator('button[data-testid="tweetButton"], button[data-testid="tweetButtonInline"]')
        if send_btn.count() > 0 and send_btn.first.is_visible() and send_btn.first.is_enabled():
            s_box = send_btn.first.bounding_box()
            if s_box:
                self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                time.sleep(random.uniform(0.35, 0.7))
                page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
            else:
                send_btn.first.click()
            self._capture_created_post_url_after_submit(
                page,
                target_url=self.last_acted_tweet_url,
                sent_text=reply_text,
                wait_sec=random.uniform(2.5, 4.0),
            )
            rl_post2 = self.detect_rate_limit_warning(page)
            if rl_post2:
                return "RATE_LIMITED", rl_post2
            return "SUCCESS", "リプライ完了"
        elif self._is_composer_still_focused(resolved_composer2):
            page.keyboard.press("Control+Enter")
            self._capture_created_post_url_after_submit(
                page,
                target_url=self.last_acted_tweet_url,
                sent_text=reply_text,
                wait_sec=2.8,
            )
            rl_post2 = self.detect_rate_limit_warning(page)
            if rl_post2:
                return "RATE_LIMITED", rl_post2
            return "SUCCESS", "リプライ完了"
        else:
            rl_comp4 = self.detect_rate_limit_warning(page)
            if rl_comp4:
                return "RATE_LIMITED", rl_comp4
            return "FAILED", "リプライ送信ボタン非活性・入力欄フォーカス喪失"

    def like_recent_post(self, target_screen_name: str, tweet_url: str = "") -> tuple[str, str]:
        """
        指定ポストまたは指定ユーザーの最新ポストにいいねを実行
        - ★ ユーザー要件対応: tweet_url が指定されている場合、取得したツイートへ直接アクセスしていいね
        - tweet_url が未指定または失敗時: プロフィール画面の最新ポストにいいね (フォールバック)
        """
        page = self.ensure_page()
        self.activate_window(force=True)
        self.last_acted_tweet_url = ""
        clean_target = normalize_screen_name(target_screen_name)
        rl_pre = self.detect_rate_limit_warning(page)
        if rl_pre:
            return "RATE_LIMITED", rl_pre
        if not clean_target and not tweet_url:
            return "FAILED", "ユーザー名不正"

        # -------------------------------------------------------------
        # A. 取得したツイートURLが指定されている場合: そのツイートへ直接アクセスしていいね
        # -------------------------------------------------------------
        if tweet_url and "/status/" in tweet_url:
            print(f"❤️ 取得ツイートへのいいね処理: {tweet_url}")
            target_tweet = self._find_tweet_on_status_page(tweet_url)
            rl_mid = self.detect_rate_limit_warning(page)
            if rl_mid:
                return "RATE_LIMITED", rl_mid
            if target_tweet:
                self.browse_profile_like_human(clean_target, context_kind="tweet", target_tweet=target_tweet)
                self.last_acted_tweet_url = self._extract_tweet_url_from_article(target_tweet) or tweet_url.split("?")[0].split("#")[0]
                try:
                    target_tweet.scroll_into_view_if_needed(timeout=3000)
                    time.sleep(0.3)
                except Exception:
                    pass

                # 既にいいね済みかチェック
                unlike_btn = target_tweet.locator('button[data-testid="unlike"], div[data-testid="unlike"]')
                if unlike_btn.count() > 0:
                    print("   ✨ 取得ツイートは既にいいね済みです。")
                    return "ALREADY_LIKED", "取得ツイートは既にいいね済"

                # いいねボタン探索
                like_btn = target_tweet.locator('button[data-testid="like"], div[data-testid="like"], button[aria-label*="いいね"], button[aria-label*="Like"]')
                if like_btn.count() > 0:
                    target_btn = like_btn.first
                    try:
                        tid_attr = str(target_btn.get_attribute("data-testid") or "").strip().lower()
                        aria_attr = str(target_btn.get_attribute("aria-label") or "").strip().lower()
                        if tid_attr == "unlike" or any(w in aria_attr for w in ("いいねを取り消す", "いいね済み", "liked", "unlike")):
                            print("   ✨ 取得ツイートは既にいいね済みです（ボタン属性判定）。")
                            return "ALREADY_LIKED", "取得ツイートは既にいいね済"
                    except Exception:
                        pass
                    try:
                        target_btn.scroll_into_view_if_needed(timeout=3000)
                        time.sleep(0.3)
                    except Exception:
                        pass

                    l_box = target_btn.bounding_box()
                    if l_box:
                        self.bezier_mouse_move(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
                        time.sleep(0.3)
                        page.mouse.click(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
                    else:
                        target_btn.click(force=True)

                    print("   ❤️ 取得ツイートにいいねをクリックしました。反映待機中...")
                    time.sleep(random.uniform(2.0, 3.2))
                    rl_post = self.detect_rate_limit_warning(page)
                    if rl_post:
                        return "RATE_LIMITED", rl_post
                    return "SUCCESS", "取得ツイートにいいね完了"
                else:
                    print("   ⚠️ 取得ツイートにいいねボタンが見つかりません。")
            else:
                if self.last_unavailable_reason:
                    return "SUSPENDED", self.last_unavailable_reason
                print("   ⚠️ 取得ツイートの読み込みに失敗しました（削除または非公開の可能性）。")
            print("   👉 プロフィール画面からの最新ツイートいいねへフォールバックします...")

        # -------------------------------------------------------------
        # B. tweet_url 未指定、または取得ツイートへのアクセス失敗時: プロフィール最新ポストへ
        # -------------------------------------------------------------
        profile_url = f"https://x.com/{clean_target}"
        print(f"❤️ 最新ポストへのいいね処理 (フォールバック): {profile_url}")

        # 0. プロフィールの描画完了を待機 (ラグ対策: ボタンが完全に表示されるまで待機)
        self.wait_for_profile_ready(clean_target, timeout=20.0)
        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            return "SUSPENDED", unavail
        self.browse_profile_like_human(clean_target, context_kind="profile")

        # 1. 鍵アカウント（非公開アカウント）かつ未フォローのチェック
        is_locked = page.locator('svg[data-testid="icon-lock"]').count() > 0
        has_follow_btn = page.locator('button[data-testid$="-follow"]').count() > 0
        if is_locked and has_follow_btn:
            print("   🔒 非公開（鍵アカウント）かつ未フォローのため、ポストを閲覧できません。")
            return "LOCKED_ACCOUNT", "鍵アカウント（未フォローのためポスト非公開）"

        # 2. タイムライン上のポスト (article[data-testid="tweet"]) の出現待機 (最大12秒)
        print("   ⏳ タイムラインから最新ポストの描画を待機中...")
        tweet_articles = page.locator('article[data-testid="tweet"]')
        start_wait_tweets = time.time()
        while time.time() - start_wait_tweets < 12.0:
            if tweet_articles.count() > 0:
                try:
                    if tweet_articles.first.is_visible():
                        break
                except Exception:
                    pass
            # 3秒経過時点でポストがまだ見えなければ少しスクロールして読み込み促進
            elapsed = time.time() - start_wait_tweets
            if elapsed > 3.0 and elapsed < 3.8:
                try:
                    page.mouse.wheel(0, 400)
                except Exception:
                    pass
            elif elapsed > 6.0 and elapsed < 6.8:
                try:
                    page.mouse.wheel(0, 500)
                except Exception:
                    pass

            # 空白タイムライン・ポスト未投稿チェック
            empty_state = page.locator('div[data-testid="emptyState"]')
            if empty_state.count() > 0 and empty_state.first.is_visible():
                e_text = empty_state.first.inner_text()
                if "ポストがありません" in e_text or "まだポストしていません" in e_text or "No posts" in e_text:
                    return "NO_POSTS", "ポストなし (未投稿)"

            time.sleep(0.4)

        if tweet_articles.count() == 0:
            if is_locked:
                return "LOCKED_ACCOUNT", "鍵アカウント（ポスト非公開）"
            return "NO_POSTS", "ポストなし (未投稿または読み込み制限)"

        # 3. 最新ポストを走査し、リプライ・リポストを除外した未いいねの通常ポストにいいねを実行
        total_tweets = tweet_articles.count()
        inspected = min(total_tweets, 8)
        all_already_liked = True
        found_original = False

        for i in range(inspected):
            tweet = tweet_articles.nth(i)
            info = self._inspect_tweet_article(tweet, expected_author=clean_target)
            if info["is_ad"] or info["is_repost"] or info["is_reply"]:
                continue
            found_original = True
            try:
                tweet.scroll_into_view_if_needed(timeout=4000)
                time.sleep(0.4)
            except Exception:
                pass

            # 既にいいね済みかチェック
            unlike_btn = tweet.locator('button[data-testid="unlike"], div[data-testid="unlike"]')
            if unlike_btn.count() > 0:
                continue

            # いいねボタン探索
            like_btn = tweet.locator('button[data-testid="like"], div[data-testid="like"], button[aria-label*="いいね"], button[aria-label*="Like"]')
            if like_btn.count() > 0:
                target_btn = like_btn.first
                try:
                    tid_attr = str(target_btn.get_attribute("data-testid") or "").strip().lower()
                    aria_attr = str(target_btn.get_attribute("aria-label") or "").strip().lower()
                    if tid_attr == "unlike" or any(w in aria_attr for w in ("いいねを取り消す", "いいね済み", "liked", "unlike")):
                        continue
                except Exception:
                    pass
                all_already_liked = False
                self.last_acted_tweet_url = self._extract_tweet_url_from_article(tweet) or ""
                try:
                    target_btn.scroll_into_view_if_needed(timeout=4000)
                    time.sleep(0.3)
                except Exception:
                    pass

                l_box = target_btn.bounding_box()
                if l_box:
                    self.bezier_mouse_move(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
                    time.sleep(0.3)
                    page.mouse.click(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
                else:
                    target_btn.click(force=True)

                print("   ❤️ いいねをクリックしました。反映待機中...")
                time.sleep(random.uniform(2.0, 3.2))
                rl_post2 = self.detect_rate_limit_warning(page)
                if rl_post2:
                    return "RATE_LIMITED", rl_post2
                return "SUCCESS", "いいね完了"
            else:
                all_already_liked = False

        if not found_original:
            return "NO_POSTS", "通常ポストなし（リプライ・リポストのみ）"

        if all_already_liked:
            return "ALREADY_LIKED", "最新ポストは全ていいね済"

        return "FAILED", "いいねボタンなし (返信・いいね制限設定)"

    def follow_user(self, target_screen_name: str) -> tuple[str, str]:
        """指定ユーザーをフォロー (プロフィール描画ラグ完全待機・リトライ付き)"""
        page = self.ensure_page()
        self.activate_window(force=True)
        clean_target = normalize_screen_name(target_screen_name)
        rl_pre = self.detect_rate_limit_warning(page)
        if rl_pre:
            return "RATE_LIMITED", rl_pre
        if not clean_target:
            return "FAILED", "ユーザー名不正"
        profile_url = f"https://x.com/{clean_target}"
        print(f"👤 フォロー処理: {profile_url}")

        # 0. プロフィールの描画完了を待機 (ラグ対策: ボタンが完全に表示されるまで待機)
        self.wait_for_profile_ready(clean_target, timeout=20.0)
        rl_wait = self.detect_rate_limit_warning(page)
        if rl_wait:
            return "RATE_LIMITED", rl_wait

        # 1. 存在しないアカウント / 凍結チェック
        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            return "SUSPENDED", unavail
        self.browse_profile_like_human(clean_target, context_kind="profile")
        try:
            body_text = page.locator('body').inner_text()
            if "このアカウントは存在しません" in body_text or "アカウントは凍結されています" in body_text or "Account suspended" in body_text or "doesn't exist" in body_text.lower():
                return "SUSPENDED", "アカウントが存在しないか凍結"
        except Exception:
            pass

        # 2. 自身のアカウントチェック
        if page.locator('button:has-text("プロフィールを編集"), a[href="/settings/profile"], button:has-text("Edit profile")').count() > 0:
            return "FAILED", "自身のアカウント"

        # 3. フォローボタンまたはフォロー中状態の探索（最大12秒間ポーリング待機）
        unfollow_selectors = [
            'button[data-testid$="-unfollow"]',
            'div[data-testid="placementTracking"] button:has-text("フォロー中")',
            'div[data-testid="placementTracking"] button:has-text("Following")',
            'button[aria-label*="Following"]',
            'button[aria-label*="フォロー中"]',
            'button:has-text("フォロー中")',
            'button:has-text("Following")'
        ]

        target_follow_btn = None
        start_find = time.time()
        print("   🔍 フォローボタンの出現を待機・探索中...")

        while time.time() - start_find < 12.0:
            # 既にフォロー中かチェック
            for sel in unfollow_selectors:
                u_loc = page.locator(sel)
                if u_loc.count() > 0:
                    try:
                        if u_loc.first.is_visible():
                            return "ALREADY_FOLLOWING", "既にフォロー中"
                    except Exception:
                        pass

            # フォローリクエスト送信済み（非公開アカウント）チェック
            req_loc = page.locator('button:has-text("リクエスト送信済み"), button:has-text("フォロー許可待ち"), button:has-text("Requested")')
            if req_loc.count() > 0 and req_loc.first.is_visible():
                return "ALREADY_FOLLOWING", "既にフォローリクエスト送信済み"

            # フォローボタン探索 (data-testid$="-follow")
            follow_candidates = page.locator('button[data-testid$="-follow"]')
            if follow_candidates.count() > 0:
                for idx in range(follow_candidates.count()):
                    cand = follow_candidates.nth(idx)
                    try:
                        if cand.is_visible():
                            target_follow_btn = cand
                            break
                    except Exception:
                        pass
            if target_follow_btn:
                break

            # placementTracking やヘッダーボタン内の探索
            track_buttons = page.locator('div[data-testid="placementTracking"] button, div[data-testid="UserProfileHeader_Items"] button, div[data-testid="UserName"] ~ div button').all()
            for b in track_buttons:
                try:
                    if not b.is_visible():
                        continue
                    txt = b.inner_text().strip()
                    if ("フォロー" in txt or "Follow" in txt) and "中" not in txt and "フォロワー" not in txt and "リクエスト" not in txt:
                        target_follow_btn = b
                        break
                    elif "フォロー中" in txt or "Following" in txt:
                        return "ALREADY_FOLLOWING", "既にフォロー中"
                    elif "リクエスト送信済み" in txt or "Requested" in txt:
                        return "ALREADY_FOLLOWING", "既にフォローリクエスト送信済み"
                except Exception:
                    pass
            if target_follow_btn:
                break

            # ページ全体のボタンから探索
            for b in page.locator('div[role="main"] button, header button').all():
                try:
                    if not b.is_visible():
                        continue
                    txt = b.inner_text().strip()
                    if txt in ["フォロー", "フォローする", "Follow"] and "中" not in txt:
                        target_follow_btn = b
                        break
                    elif "フォロー中" in txt or "Following" in txt:
                        return "ALREADY_FOLLOWING", "既にフォロー中"
                except Exception:
                    pass
            if target_follow_btn:
                break

            time.sleep(0.4)

        if not target_follow_btn:
            # 最終チェック: もし既にフォロー中だったか
            for sel in unfollow_selectors:
                if page.locator(sel).count() > 0:
                    return "ALREADY_FOLLOWING", "既にフォロー中"
            return "FAILED", "フォローボタンなし"

        # クリック直前の重複クリック防止チェック（既にフォロー中/リクエスト済の誤クリック・解除防止）
        try:
            f_tid = str(target_follow_btn.get_attribute("data-testid") or "").strip().lower()
            f_aria = str(target_follow_btn.get_attribute("aria-label") or "").strip().lower()
            f_txt = str(target_follow_btn.inner_text() or "").strip().lower()
            combined_f = f"{f_aria} {f_txt}"
            if f_tid.endswith("-unfollow") or any(w in combined_f for w in ("フォロー中", "following", "リクエスト送信済み", "フォロー許可待ち", "requested", "フォロー解除", "unfollow")):
                return "ALREADY_FOLLOWING", "既にフォロー中"
        except Exception:
            pass

        try:
            target_follow_btn.scroll_into_view_if_needed(timeout=5000)
            time.sleep(0.4)
        except Exception:
            pass

        b_box = target_follow_btn.bounding_box()
        if b_box:
            self.bezier_mouse_move(b_box["x"] + b_box["width"] / 2, b_box["y"] + b_box["height"] / 2)
            time.sleep(0.4)
            page.mouse.click(b_box["x"] + b_box["width"] / 2, b_box["y"] + b_box["height"] / 2)
        else:
            target_follow_btn.click(force=True)

        print("   🖱️ フォローボタンをクリックしました。反映を待機中...")
        time.sleep(random.uniform(2.0, 3.5))

        # 確認ダイアログ（非公開アカウントのフォローリクエスト等）が出た場合の処理
        confirm_btn = page.locator('button[data-testid="confirmationSheetConfirm"]')
        if confirm_btn.count() > 0:
            try:
                confirm_btn.click(force=True)
                time.sleep(1.0)
            except Exception:
                pass

        rl_follow_post = self.detect_rate_limit_warning(page)
        if rl_follow_post:
            return "RATE_LIMITED", rl_follow_post

        return "SUCCESS", "フォロー完了"

    def quote_tweet(self, target_screen_name: str, quote_text: str, tweet_url: str = "") -> tuple[str, str]:
        """
        指定ポストまたは指定ユーザーの最新ポストを引用リツイート (プロフィール描画ラグ完全待機対応)
        - ★ ユーザー要件対応: tweet_url が指定されている場合、取得したツイートへ直接アクセスして引用RT
        - tweet_url が未指定または失敗時: プロフィール画面の最新ポストを引用RT (フォールバック)
        """
        page = self.ensure_page()
        self.activate_window(force=True)
        self.last_acted_tweet_url = ""
        self.last_created_post_url = ""
        clean_target = normalize_screen_name(target_screen_name)
        rl_pre = self.detect_rate_limit_warning(page)
        if rl_pre:
            return "RATE_LIMITED", rl_pre
        if not clean_target and not tweet_url:
            return "FAILED", "ユーザー名不正"

        # テンプレート変数の自動解決
        if any(tag in quote_text for tag in ["{name}", "{名前}", "{アカウント名}", "{full_name}", "{表示名}", "{id}", "{mention}"]):
            disp = self.get_profile_display_name(clean_target) if clean_target else ""
            quote_text = format_template_message(quote_text, disp, clean_target)

        # -------------------------------------------------------------
        # A. 取得したツイートURLが指定されている場合: そのツイートへ直接アクセスして引用RT
        # -------------------------------------------------------------
        if tweet_url and "/status/" in tweet_url:
            print(f"🔁 取得ツイートへの引用リツイート処理: {tweet_url}")
            target_tweet = self._find_tweet_on_status_page(tweet_url)
            rl_mid = self.detect_rate_limit_warning(page)
            if rl_mid:
                return "RATE_LIMITED", rl_mid
            if target_tweet:
                self.browse_profile_like_human(clean_target, context_kind="tweet", target_tweet=target_tweet)
                self.last_acted_tweet_url = self._extract_tweet_url_from_article(target_tweet) or tweet_url.split("?")[0].split("#")[0]
                retweet_btn = target_tweet.locator('button[data-testid="retweet"]')
                if retweet_btn.count() > 0:
                    r_box = retweet_btn.first.bounding_box()
                    if r_box:
                        self.bezier_mouse_move(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
                        time.sleep(0.4)
                        page.mouse.click(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
                    else:
                        retweet_btn.first.click()

                    time.sleep(1.2)
                    quote_menu = page.locator('a[href*="/retweet"], div[role="menuitem"]').filter(has_text="引用")
                    if quote_menu.count() == 0:
                        quote_menu = page.locator('div[role="menuitem"]').filter(has_text="Quote")

                    if quote_menu.count() > 0:
                        q_box = quote_menu.first.bounding_box()
                        if q_box:
                            self.bezier_mouse_move(q_box["x"] + q_box["width"] / 2, q_box["y"] + q_box["height"] / 2)
                            time.sleep(random.uniform(0.2, 0.45))
                            page.mouse.click(q_box["x"] + q_box["width"] / 2, q_box["y"] + q_box["height"] / 2)
                        else:
                            quote_menu.first.click()
                        time.sleep(random.uniform(1.2, 2.0))
                        composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')
                        try:
                            composer.first.wait_for(timeout=6000)
                        except Exception:
                            pass
                        if composer.count() > 0 and composer.first.is_visible():
                            print("   ⌨️ 人間らしいタイピングで取得ツイートへの引用文面を1文字ずつ入力中...")
                            typed_q1, _ = self._prepare_and_type_into_composer(
                                page, composer.first, quote_text, action_label="取得ツイート引用RT"
                            )
                            if not typed_q1:
                                rl_qf1 = self.detect_rate_limit_warning(page)
                                if rl_qf1:
                                    return "RATE_LIMITED", rl_qf1
                                print("   🚫 引用RT入力欄へのフォーカス維持/DOM反映に失敗したため、ページ遷移/検索欄誤入力を防ぐため中断します。", flush=True)
                                return "FAILED", "引用RT入力欄フォーカス/反映失敗 (誤爆防止中断)"
                            time.sleep(random.uniform(0.9, 1.7))

                            cur_uq1 = str(getattr(page, "url", "") or "").lower()
                            if "/explore" in cur_uq1 or cur_uq1.split("?")[0].rstrip("/").endswith("/search"):
                                return "FAILED", "引用RT送信前に検索画面へ遷移したため中断"

                            send_btn = page.locator('button[data-testid="tweetButton"], button[data-testid="tweetButtonInline"]')
                            if send_btn.count() > 0 and send_btn.first.is_visible() and send_btn.first.is_enabled():
                                s_box = send_btn.first.bounding_box()
                                if s_box:
                                    self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                                    time.sleep(random.uniform(0.35, 0.7))
                                    page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                                else:
                                    send_btn.first.click()
                                self._capture_created_post_url_after_submit(
                                    page,
                                    target_url=self.last_acted_tweet_url or tweet_url,
                                    sent_text=quote_text,
                                    wait_sec=random.uniform(2.8, 3.8),
                                )
                                rl_q1 = self.detect_rate_limit_warning(page)
                                if rl_q1:
                                    return "RATE_LIMITED", rl_q1
                                return "SUCCESS", "取得ツイートに引用RT完了"
                            else:
                                rl_qbtn1 = self.detect_rate_limit_warning(page)
                                if rl_qbtn1:
                                    return "RATE_LIMITED", rl_qbtn1
                                return "FAILED", "引用RT送信ボタン非活性"
                else:
                    print("   ⚠️ 取得ツイートにリツイートボタンが見つかりません。")
            else:
                if self.last_unavailable_reason:
                    return "SUSPENDED", self.last_unavailable_reason
                print("   ⚠️ 取得ツイートが見つかりませんでした。")
            print("   👉 プロフィール画面からの最新ツイート引用RTへフォールバックします...")

        # -------------------------------------------------------------
        # B. tweet_url 未指定、またはアクセス失敗時: プロフィール最新ポストへ
        # -------------------------------------------------------------
        profile_url = f"https://x.com/{clean_target}"
        print(f"🔁 最新ポストへの引用リツイート処理 (フォールバック): {profile_url}")

        # 0. プロフィールの描画完了を待機 (ラグ対策)
        self.wait_for_profile_ready(clean_target, timeout=20.0)
        rl_qwait = self.detect_rate_limit_warning(page)
        if rl_qwait:
            return "RATE_LIMITED", rl_qwait
        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            return "SUSPENDED", unavail
        self.browse_profile_like_human(clean_target, context_kind="profile")

        try:
            current_url = page.url.lower().rstrip("/")
            expected_prefix = f"x.com/{clean_target.lower()}"
            if expected_prefix not in current_url:
                page.goto(profile_url, timeout=35000, wait_until="domcontentloaded")
                time.sleep(random.uniform(2.5, 4.0))
        except Exception as e:
            return "FAILED", f"アクセス失敗: {e}"

        tweet_articles = page.locator('article[data-testid="tweet"]')
        try:
            tweet_articles.first.wait_for(timeout=7000)
        except Exception:
            return "NO_POSTS", "ポストなし"

        first_tweet, _ = self._find_first_original_tweet_on_profile(page, clean_target, max_scan=8)
        if first_tweet is None:
            return "NO_POSTS", "通常ポストなし（リプライ・リポストのみ）"
        self.last_acted_tweet_url = self._extract_tweet_url_from_article(first_tweet) or ""
        retweet_btn = first_tweet.locator('button[data-testid="retweet"]')
        if retweet_btn.count() == 0:
            return "FAILED", "RTボタンなし"

        r_box = retweet_btn.first.bounding_box()
        if r_box:
            self.bezier_mouse_move(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
            time.sleep(0.4)
            page.mouse.click(r_box["x"] + r_box["width"] / 2, r_box["y"] + r_box["height"] / 2)
        else:
            retweet_btn.first.click()

        time.sleep(1.2)
        quote_menu = page.locator('a[href*="/retweet"], div[role="menuitem"]').filter(has_text="引用")
        if quote_menu.count() == 0:
            quote_menu = page.locator('div[role="menuitem"]').filter(has_text="Quote")

        if quote_menu.count() > 0:
            q_box = quote_menu.first.bounding_box()
            if q_box:
                self.bezier_mouse_move(q_box["x"] + q_box["width"] / 2, q_box["y"] + q_box["height"] / 2)
                time.sleep(random.uniform(0.2, 0.45))
                page.mouse.click(q_box["x"] + q_box["width"] / 2, q_box["y"] + q_box["height"] / 2)
            else:
                quote_menu.first.click()
            time.sleep(random.uniform(1.2, 2.0))
            composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')
            try:
                composer.first.wait_for(timeout=6000)
            except Exception:
                pass
            if composer.count() > 0 and composer.first.is_visible():
                print("   ⌨️ 人間らしいタイピングで引用文面を1文字ずつ入力中...")
                typed_q2, _ = self._prepare_and_type_into_composer(
                    page, composer.first, quote_text, action_label="引用RT"
                )
                if not typed_q2:
                    rl_qf2 = self.detect_rate_limit_warning(page)
                    if rl_qf2:
                        return "RATE_LIMITED", rl_qf2
                    print("   🚫 引用RT入力欄へのフォーカス維持/DOM反映に失敗したため、ページ遷移/検索欄誤入力を防ぐため中断します。", flush=True)
                    return "FAILED", "引用RT入力欄フォーカス/反映失敗 (誤爆防止中断)"
                time.sleep(random.uniform(0.9, 1.7))

                cur_uq2 = str(getattr(page, "url", "") or "").lower()
                if "/explore" in cur_uq2 or cur_uq2.split("?")[0].rstrip("/").endswith("/search"):
                    return "FAILED", "引用RT送信前に検索画面へ遷移したため中断"

                send_btn = page.locator('button[data-testid="tweetButton"], button[data-testid="tweetButtonInline"]')
                if send_btn.count() > 0 and send_btn.first.is_visible() and send_btn.first.is_enabled():
                    s_box = send_btn.first.bounding_box()
                    if s_box:
                        self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                        time.sleep(random.uniform(0.35, 0.7))
                        page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                    else:
                        send_btn.first.click()
                    self._capture_created_post_url_after_submit(
                        page,
                        target_url=self.last_acted_tweet_url,
                        sent_text=quote_text,
                        wait_sec=random.uniform(2.8, 3.8),
                    )
                    rl_q2 = self.detect_rate_limit_warning(page)
                    if rl_q2:
                        return "RATE_LIMITED", rl_q2
                    return "SUCCESS", "引用RT完了"
                else:
                    rl_qbtn2 = self.detect_rate_limit_warning(page)
                    if rl_qbtn2:
                        return "RATE_LIMITED", rl_qbtn2
                    return "FAILED", "引用RT送信ボタン非活性"
        rl_qend = self.detect_rate_limit_warning(page)
        if rl_qend:
            return "RATE_LIMITED", rl_qend
        return "FAILED", "引用RT失敗"

    def _extract_tweet_id(self, url: str) -> str:
        if not url:
            return ""
        m = re.search(r'/status/(\d+)', str(url))
        return m.group(1) if m else ""

    def _get_tweet_author_handle(self, tweet_el) -> str:
        """article要素から投稿者のハンドルID(@なし・小文字)を取得"""
        if tweet_el is None:
            return ""
        try:
            handle = tweet_el.evaluate("""(el) => {
                const userBox = el.querySelector('[data-testid="User-Name"]');
                if (!userBox) return '';
                const links = Array.from(userBox.querySelectorAll('a[role="link"]'));
                for (const a of links) {
                    const h = (a.getAttribute('href') || '').trim();
                    if (h.startsWith('/') && !h.startsWith('/i/') && !h.includes('/status/')) {
                        const seg = h.replace(/^\\/+/, '').split('/')[0].split('?')[0].trim();
                        if (seg) return seg.toLowerCase();
                    }
                }
                return '';
            }""")
            return str(handle or "").strip().lstrip("@").lower()
        except Exception:
            return ""

    def _capture_created_post_url_after_submit(
        self,
        page,
        target_url: str = "",
        sent_text: str = "",
        wait_sec: float = 3.2,
    ) -> str:
        """リプライ/引用RT送信直後にトーストリンクまたは画面上の自分投稿から投稿URLを捕捉"""
        clean_own = normalize_screen_name(self.current_account_id).lower()
        target_tid = self._extract_tweet_id(target_url)
        snip_clean = re.sub(r'\s+', '', str(sent_text or ""))[:24]
        start_ts = time.time()
        found_url = ""

        while time.time() - start_ts < wait_sec:
            try:
                toast_links = page.locator('div[data-testid="toast"] a[href*="/status/"]')
                for idx in range(toast_links.count()):
                    href = toast_links.nth(idx).get_attribute("href") or ""
                    cand_tid = self._extract_tweet_id(href)
                    if cand_tid and cand_tid != target_tid:
                        clean_href = href.split("?")[0].split("#")[0]
                        found_url = f"https://x.com{clean_href}" if clean_href.startswith("/") else clean_href
                        break
                if found_url:
                    break
            except Exception:
                pass

            if clean_own:
                try:
                    articles = page.locator('article[data-testid="tweet"]')
                    cnt = min(articles.count(), 12)
                    for idx in range(cnt - 1, -1, -1):
                        art = articles.nth(idx)
                        cand_url = self._extract_tweet_url_from_article(art)
                        cand_tid = self._extract_tweet_id(cand_url)
                        if not cand_tid or cand_tid == target_tid:
                            continue
                        author = self._get_tweet_author_handle(art)
                        if author and author == clean_own:
                            t_txt = ""
                            try:
                                t_el = art.locator('div[data-testid="tweetText"]')
                                if t_el.count() > 0:
                                    t_txt = re.sub(r'\s+', '', t_el.first.inner_text() or "")
                            except Exception:
                                pass
                            if (not snip_clean) or (t_txt and snip_clean[:min(10, len(snip_clean))] in t_txt) or idx > 0:
                                found_url = cand_url
                                break
                    if found_url:
                        break
                except Exception:
                    pass
            time.sleep(0.3)

        elapsed = time.time() - start_ts
        min_wait = min(wait_sec, 2.5)
        if elapsed < min_wait:
            time.sleep(min_wait - elapsed)

        if found_url:
            self.last_created_post_url = found_url
        return found_url

    def unfollow_user(self, target_screen_name: str) -> tuple[str, str]:
        """指定ユーザーのフォローを解除 (戻り値: 'DELETED' | 'ALREADY_REMOVED' | 'FAILED', 詳細)"""
        page = self.ensure_page()
        clean_target = normalize_screen_name(target_screen_name)
        if not clean_target:
            return "FAILED", "ユーザー名不正"

        print(f"🧹 [自動フォロー解除] https://x.com/{clean_target}")
        self.wait_for_profile_ready(clean_target, timeout=20.0)

        unavail = self.last_unavailable_reason or self._detect_unavailable_account_reason(page)
        if unavail:
            return "ALREADY_REMOVED", f"アカウント利用不可のため解除済扱い ({unavail})"

        unfollow_selectors = [
            'button[data-testid$="-unfollow"]',
            'div[data-testid="placementTracking"] button:has-text("フォロー中")',
            'div[data-testid="placementTracking"] button:has-text("Following")',
            'button[aria-label*="Following"]',
            'button[aria-label*="フォロー中"]',
            'button:has-text("リクエスト送信済み")',
            'button:has-text("Requested")',
        ]
        follow_selectors = [
            'button[data-testid$="-follow"]',
            'div[data-testid="placementTracking"] button:has-text("フォローする")',
            'div[data-testid="placementTracking"] button:has-text("Follow")',
        ]

        target_unfollow_btn = None
        start_find = time.time()
        while time.time() - start_find < 10.0:
            for sel in unfollow_selectors:
                u_loc = page.locator(sel)
                if u_loc.count() > 0:
                    try:
                        if u_loc.first.is_visible():
                            target_unfollow_btn = u_loc.first
                            break
                    except Exception:
                        pass
            if target_unfollow_btn:
                break

            for fsel in follow_selectors:
                f_loc = page.locator(fsel)
                if f_loc.count() > 0:
                    try:
                        if f_loc.first.is_visible():
                            txt = (f_loc.first.inner_text() or "").strip()
                            if "フォロー中" not in txt and "Following" not in txt:
                                return "ALREADY_REMOVED", "既にフォロー解除済み"
                    except Exception:
                        pass
            time.sleep(0.4)

        if not target_unfollow_btn:
            return "FAILED", "フォロー解除ボタンが見つかりません"

        try:
            target_unfollow_btn.scroll_into_view_if_needed(timeout=4000)
            time.sleep(0.3)
        except Exception:
            pass

        u_box = target_unfollow_btn.bounding_box()
        if u_box:
            self.bezier_mouse_move(u_box["x"] + u_box["width"] / 2, u_box["y"] + u_box["height"] / 2)
            time.sleep(0.3)
            page.mouse.click(u_box["x"] + u_box["width"] / 2, u_box["y"] + u_box["height"] / 2)
        else:
            target_unfollow_btn.click(force=True)

        time.sleep(0.8)
        confirm_btn = page.locator('button[data-testid="confirmationSheetConfirm"]')
        try:
            confirm_btn.first.wait_for(timeout=5000)
            if confirm_btn.count() > 0 and confirm_btn.first.is_visible():
                confirm_btn.first.click(force=True)
        except Exception:
            pass

        time.sleep(random.uniform(1.8, 2.8))
        return "DELETED", "フォロー解除完了"

    def unlike_post(self, target_screen_name: str = "", tweet_url: str = "") -> tuple[str, str]:
        """指定投稿のいいねを解除 (戻り値: 'DELETED' | 'ALREADY_REMOVED' | 'FAILED', 詳細)"""
        page = self.ensure_page()
        clean_target = normalize_screen_name(target_screen_name)
        if not tweet_url or "/status/" not in tweet_url:
            return "FAILED", "いいね解除対象ポストURLが未指定"

        print(f"🧹 [自動いいね解除] {tweet_url}")
        target_tweet = self._find_tweet_on_status_page(tweet_url)
        if target_tweet is None:
            if self.last_unavailable_reason:
                return "ALREADY_REMOVED", f"元投稿が削除/利用不可 ({self.last_unavailable_reason})"
            try:
                btxt = page.locator("body").inner_text()
                if any(k in btxt for k in ["このポストは削除されました", "存在しません", "This Post was deleted", "Post is unavailable", "Hmm...this page"]):
                    return "ALREADY_REMOVED", "元投稿は既に削除済み"
            except Exception:
                pass
            return "FAILED", "対象ポストを読み込めません"

        try:
            target_tweet.scroll_into_view_if_needed(timeout=3000)
            time.sleep(0.3)
        except Exception:
            pass

        unlike_btn = target_tweet.locator('button[data-testid="unlike"], div[data-testid="unlike"]')
        if unlike_btn.count() > 0:
            btn = unlike_btn.first
            l_box = btn.bounding_box()
            if l_box:
                self.bezier_mouse_move(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
                time.sleep(0.3)
                page.mouse.click(l_box["x"] + l_box["width"] / 2, l_box["y"] + l_box["height"] / 2)
            else:
                btn.click(force=True)
            time.sleep(random.uniform(1.8, 2.8))
            return "DELETED", "いいね解除完了"

        like_btn = target_tweet.locator('button[data-testid="like"], div[data-testid="like"]')
        if like_btn.count() > 0:
            return "ALREADY_REMOVED", "既にいいね解除済み"

        return "FAILED", f"@{clean_target or 'target'} のいいねボタンが見つかりません"

    def _delete_own_tweet_article(self, page, article_el, clean_own: str) -> tuple[bool, str]:
        """投稿者が自分自身であることを検証した上で、caretメニュー→削除→確定を実行"""
        if article_el is None:
            return False, "対象ポストなし"
        author = self._get_tweet_author_handle(article_el)
        if clean_own and author and author != clean_own.lower():
            return False, f"他人のポスト(@{author})のため削除中止"

        try:
            article_el.scroll_into_view_if_needed(timeout=3000)
            time.sleep(0.3)
        except Exception:
            pass

        caret_btn = article_el.locator('button[data-testid="caret"]')
        if caret_btn.count() == 0:
            return False, "メニューボタン(caret)なし"

        c_box = caret_btn.first.bounding_box()
        if c_box:
            self.bezier_mouse_move(c_box["x"] + c_box["width"] / 2, c_box["y"] + c_box["height"] / 2)
            time.sleep(0.3)
            page.mouse.click(c_box["x"] + c_box["width"] / 2, c_box["y"] + c_box["height"] / 2)
        else:
            caret_btn.first.click(force=True)

        time.sleep(0.8)
        del_item = None
        menu_items = page.locator('div[role="menuitem"]')
        for idx in range(menu_items.count()):
            mi = menu_items.nth(idx)
            try:
                if not mi.is_visible():
                    continue
                txt = (mi.inner_text() or "").strip()
                if txt in ("削除", "Delete") or ((txt.startswith("削除") or txt.startswith("Delete")) and "リスト" not in txt and "List" not in txt):
                    del_item = mi
                    break
            except Exception:
                pass

        if del_item is None:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False, "削除メニュー項目なし（自投稿以外または削除不可）"

        del_item.click(force=True)
        time.sleep(0.8)
        confirm_btn = page.locator('button[data-testid="confirmationSheetConfirm"]')
        try:
            confirm_btn.first.wait_for(timeout=5000)
            if confirm_btn.count() > 0 and confirm_btn.first.is_visible():
                confirm_btn.first.click(force=True)
                time.sleep(random.uniform(2.0, 3.0))
                return True, "削除完了"
        except Exception as e:
            return False, f"削除確定ボタン待機失敗: {e}"
        return False, "削除確定失敗"

    def delete_reply_or_quote(
        self,
        action_type: str,
        own_account_id: str,
        own_post_url: str = "",
        target_url: str = "",
        snippet: str = "",
    ) -> tuple[str, str]:
        """
        自分が送信したリプライまたは引用リツイートを削除。
        Stage A: own_post_url の直接アクセス＆削除
        Stage B: 対象ポストスレッドまたは自プロフィールからの安全照合削除
        戻り値: ('DELETED' | 'ALREADY_REMOVED' | 'FAILED', 詳細)
        """
        page = self.ensure_page()
        clean_own = normalize_screen_name(own_account_id or self.current_account_id).lower()
        if not clean_own:
            return "FAILED", "自アカウントID不明のため削除中止"

        act_label = "引用RT削除" if str(action_type or "").upper() == "QUOTE" else "リプライ削除"
        target_tid = self._extract_tweet_id(target_url)
        own_tid = self._extract_tweet_id(own_post_url)
        snip_clean = re.sub(r'\s+', '', str(snippet or ""))
        for prefix in ("[自動削除済]", "[自動解除済]"):
            snip_clean = snip_clean.replace(prefix, "")
        snip_key = snip_clean[:18]

        # Stage A: 自分のポストURLが記録されている場合
        if own_post_url and "/status/" in own_post_url:
            print(f"🧹 [自動{act_label}] 自ポストURLへアクセス: {own_post_url}")
            art = self._find_tweet_on_status_page(own_post_url)
            if art is not None:
                found_url = self._extract_tweet_url_from_article(art)
                found_tid = self._extract_tweet_id(found_url)
                if not own_tid or not found_tid or found_tid == own_tid:
                    ok, det = self._delete_own_tweet_article(page, art, clean_own)
                    if ok:
                        return "DELETED", f"自ポスト削除完了 ({own_post_url})"
                    return "FAILED", det
            else:
                try:
                    btxt = page.locator("body").inner_text()
                    if any(k in btxt for k in ["このポストは削除されました", "存在しません", "This Post was deleted", "Post is unavailable", "Hmm...this page"]):
                        return "ALREADY_REMOVED", "自ポストは既に削除済み"
                except Exception:
                    pass

        # Stage B-1: リプライの場合、元ツイート詳細画面から自分の返信を探す
        if str(action_type or "").upper() == "REPLY" and target_url and "/status/" in target_url:
            print(f"🧹 [自動{act_label}] 元ポストスレッドから自分の返信を探索: {target_url}")
            self._find_tweet_on_status_page(target_url)
            articles = page.locator('article[data-testid="tweet"]')
            for idx in range(min(articles.count(), 15)):
                art = articles.nth(idx)
                cand_tid = self._extract_tweet_id(self._extract_tweet_url_from_article(art))
                if target_tid and cand_tid == target_tid:
                    continue
                author = self._get_tweet_author_handle(art)
                if author != clean_own:
                    continue
                t_txt = ""
                try:
                    te = art.locator('div[data-testid="tweetText"]')
                    if te.count() > 0:
                        t_txt = re.sub(r'\s+', '', te.first.inner_text() or "")
                except Exception:
                    pass
                if (len(snip_key) >= 6 and snip_key[:min(12, len(snip_key))] in t_txt) or (target_tid and len(snip_key) == 0):
                    ok, det = self._delete_own_tweet_article(page, art, clean_own)
                    if ok:
                        return "DELETED", "元スレッドから自リプライ削除完了"

        # Stage B-2: 自分のプロフィール /with_replies (or プロフィール) から安全照合して削除
        if not target_tid and len(snip_key) < 6:
            return "FAILED", "自ポストURL・元URL・本文スニペットがいずれも不足しているため安全のため削除を見送ります"

        scan_url = f"https://x.com/{clean_own}/with_replies" if str(action_type or "").upper() == "REPLY" else f"https://x.com/{clean_own}"
        print(f"🧹 [自動{act_label}] 自アカウントタイムライン探索: {scan_url}")
        try:
            page.goto(scan_url, timeout=35000, wait_until="domcontentloaded")
            time.sleep(random.uniform(2.5, 3.8))
        except Exception as e:
            return "FAILED", f"自タイムライン読込失敗: {e}"

        for scroll_pass in range(3):
            articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
            if articles.count() == 0:
                articles = page.locator('article[data-testid="tweet"]')
            for idx in range(min(articles.count(), 18)):
                art = articles.nth(idx)
                author = self._get_tweet_author_handle(art)
                if author != clean_own:
                    continue
                cand_tid = self._extract_tweet_id(self._extract_tweet_url_from_article(art))
                if target_tid and cand_tid == target_tid:
                    continue

                matched = False
                if target_tid:
                    try:
                        if art.locator(f'a[href*="/status/{target_tid}"]').count() > 0:
                            matched = True
                    except Exception:
                        pass
                if not matched and len(snip_key) >= 6:
                    try:
                        te = art.locator('div[data-testid="tweetText"]')
                        t_txt = re.sub(r'\s+', '', te.first.inner_text() or "") if te.count() > 0 else ""
                        if snip_key[:min(14, len(snip_key))] in t_txt:
                            matched = True
                    except Exception:
                        pass
                if matched:
                    ok, det = self._delete_own_tweet_article(page, art, clean_own)
                    if ok:
                        return "DELETED", f"タイムライン照合により{act_label}完了"
                    return "FAILED", det

            if scroll_pass < 2:
                try:
                    page.mouse.wheel(0, 900)
                    time.sleep(1.5)
                except Exception:
                    break

        return "FAILED", f"削除対象の自ポストが見つかりませんでした"

    def check_shadowban_radar(
        self,
        account_id: str,
        timeout_sec: float = 60.0,
        stop_checker=None,
    ) -> dict:
        """
        https://shadowbanradar.com/ja を別の一時タブで開き、指定アカウントIDを入力して
        シャドウバン有無を判定する。
        戻り値:
          {
            "status": "CLEAN" | "SHADOWBANNED" | "ERROR",
            "is_shadowbanned": bool,
            "details": str,
          }
        ※ 通信エラーやサイト障害時は "ERROR" (is_shadowbanned=False) を返し誤削除を防止する。
        """
        clean_id = normalize_screen_name(account_id or self.current_account_id)
        if not clean_id:
            return {"status": "ERROR", "is_shadowbanned": False, "details": "アカウントID不明"}

        self.ensure_page()
        if self.context is None:
            return {"status": "ERROR", "is_shadowbanned": False, "details": "ブラウザコンテキスト未起動"}

        helper_page = None
        self._allow_helper_tab_count = getattr(self, "_allow_helper_tab_count", 0) + 1
        try:
            helper_page = self.context.new_page()
            self._helper_pages.add(helper_page)
            helper_page.goto("https://shadowbanradar.com/ja", timeout=40000, wait_until="domcontentloaded")
            try:
                helper_page.wait_for_load_state("networkidle", timeout=8000)
            except Exception:
                pass
            time.sleep(1.5)

            try:
                close_notice = helper_page.locator('button[aria-label="お知らせを閉じる"]')
                if close_notice.count() > 0 and close_notice.first.is_visible():
                    close_notice.first.click(timeout=2000)
                    time.sleep(0.3)
            except Exception:
                pass

            inp = helper_page.locator('input[aria-label="Xユーザー名"], input[placeholder="@ユーザー名"], input[placeholder*="ユーザー"], input[type="text"]').first
            inp.wait_for(state="visible", timeout=20000)
            # SPAハイドレーション完了・操作可能状態まで待機
            hyd_deadline = time.time() + 8.0
            while time.time() < hyd_deadline:
                if stop_checker:
                    stop_checker()
                try:
                    if inp.is_visible() and inp.is_enabled():
                        break
                except Exception:
                    pass
                time.sleep(0.3)

            inp.click(timeout=4000)
            inp.fill("")
            time.sleep(0.2)
            inp.fill(clean_id)
            time.sleep(0.4)
            try:
                cur_val = (inp.input_value() or "").strip().lstrip("@")
                if clean_id.lower() not in cur_val.lower():
                    inp.click(timeout=3000)
                    inp.type(clean_id, delay=35)
                    time.sleep(0.3)
            except Exception:
                pass

            sub_btn = inp.locator('xpath=ancestor::form[1]//button[@type="submit"]')
            if sub_btn.count() == 0:
                sub_btn = helper_page.locator('button[type="submit"]:has-text("チェック"), button:has-text("チェック"), button[type="submit"]').first
            else:
                sub_btn = sub_btn.first

            btn_deadline = time.time() + 8.0
            while time.time() < btn_deadline:
                if stop_checker:
                    stop_checker()
                try:
                    if sub_btn.is_visible() and sub_btn.is_enabled():
                        break
                except Exception:
                    pass
                time.sleep(0.3)

            try:
                sub_btn.click(timeout=5000)
            except Exception:
                try:
                    inp.press("Enter")
                except Exception:
                    pass

            deadline = time.time() + max(15.0, float(timeout_sec or 60.0))
            saw_busy = False
            retried_submit = False
            start_ts = time.time()
            loading_markers = (
                "チェック中",
                "確認中",
                "分析中",
                "スキャン中",
                "読み込み中",
                "検索中",
                "checking",
                "loading",
                "scanning",
                "analyzing",
            )
            err_markers = (
                "見つかりませんでした",
                "アカウントが見つかりません",
                "not found",
                "does not exist",
                "suspended",
                "凍結",
                "非公開",
                "protected",
                "rate limit",
                "too many requests",
                "エラーが発生",
                "try again later",
            )

            while time.time() < deadline:
                if stop_checker:
                    stop_checker()
                try:
                    if helper_page.is_closed():
                        break
                except Exception:
                    break

                try:
                    busy_attr = str(sub_btn.get_attribute("aria-busy") or "").lower()
                except Exception:
                    busy_attr = ""
                if busy_attr == "true":
                    saw_busy = True

                try:
                    res = helper_page.evaluate(
                        """() => {
                            const main = document.querySelector('main') || document.body;
                            if (!main) return { text: '', fullText: '' };
                            const clone = main.cloneNode(true);
                            // FAQアコーディオンや料金プラン等を除外して検査結果領域のみ抽出
                            clone.querySelectorAll('[data-slot="accordion"], [data-slot="accordion-content"], footer, nav').forEach(n => n.remove());
                            const secText = (clone.innerText || '').trim();
                            const fullText = (main.innerText || '').trim();
                            return { text: secText, fullText: fullText };
                        }"""
                    )
                except Exception:
                    res = {}

                sec_txt = str((res or {}).get("text") or "")
                sec_low = sec_txt.lower()
                elapsed = time.time() - start_ts
                is_loading = (busy_attr == "true") or any(m in sec_low for m in loading_markers)
                if is_loading:
                    saw_busy = True

                clean_hit = (
                    ("シャドウバンは検出されませんでした" in sec_txt)
                    or ("no shadowban detected" in sec_low)
                    or ("not shadowbanned" in sec_low)
                )
                ban_hit = (
                    ("シャドウバンが検出されました" in sec_txt)
                    or ("shadowban detected" in sec_low)
                )

                # 初回クリックがSPAハイドレーション途中の空振りだった場合のみ1回再送信
                if (not retried_submit) and (not saw_busy) and (not clean_hit) and (not ban_hit) and elapsed >= 3.0:
                    retried_submit = True
                    try:
                        if sub_btn.is_visible() and sub_btn.is_enabled():
                            sub_btn.click(timeout=3000)
                        else:
                            inp.press("Enter")
                    except Exception:
                        try:
                            inp.press("Enter")
                        except Exception:
                            pass
                    time.sleep(0.8)
                    continue

                if (saw_busy and not is_loading) or (elapsed >= 2.2 and (clean_hit or ban_hit)):
                    if clean_hit and not ban_hit:
                        return {"status": "CLEAN", "is_shadowbanned": False, "details": "シャドウバンなし"}
                    if ban_hit and not clean_hit:
                        ban_parts = []
                        for lbl_key, lbl_ja in (
                            ("search ban", "サーチバン"),
                            ("サーチバン", "サーチバン"),
                            ("search suggestion ban", "サジェストバン"),
                            ("サジェストバン", "サジェストバン"),
                            ("ghost ban", "ゴーストバン"),
                            ("ゴーストバン", "ゴーストバン"),
                            ("reply deboosting", "リプライデブースティング"),
                            ("リプライデブースティング", "リプライデブースティング"),
                        ):
                            if lbl_key in sec_low and lbl_ja not in ban_parts:
                                ban_parts.append(lbl_ja)
                        det_str = " / ".join(ban_parts) if ban_parts else "シャドウバン検出"
                        return {"status": "SHADOWBANNED", "is_shadowbanned": True, "details": det_str}

                # 読み込み中でない場合のみ、一定経過後にエラー判定（初期描画ラグの誤判定を防止）
                if (not clean_hit and not ban_hit) and (not is_loading) and (saw_busy or elapsed >= 5.0):
                    if any(m in sec_low for m in err_markers):
                        return {"status": "ERROR", "is_shadowbanned": False, "details": "アカウント取得不可またはサイト制限応答"}

                time.sleep(0.8)

            return {"status": "ERROR", "is_shadowbanned": False, "details": f"Shadowban Radar 判定タイムアウト ({float(timeout_sec or 60.0):.0f}秒)"}
        except Exception as e:
            return {"status": "ERROR", "is_shadowbanned": False, "details": f"Shadowban Radar 検査エラー: {e}"}
        finally:
            self._allow_helper_tab_count = max(0, getattr(self, "_allow_helper_tab_count", 1) - 1)
            if helper_page is not None:
                try:
                    self._helper_pages.discard(helper_page)
                except Exception:
                    pass
                try:
                    helper_page.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
                try:
                    if not helper_page.is_closed():
                        helper_page.close()
                except Exception:
                    pass

    def delete_all_posts_and_replies(
        self,
        own_account_id: str,
        stop_checker=None,
        pause_checker=None,
        logger=None,
        max_deletes_per_tab: int = 200,
    ) -> dict:
        """
        シャドウバン検知時の復旧前処理として、該当アカウント自身の既存ポスト・リプライ・リポストを全削除する。
        /with_replies（ポスト＋返信一覧）→ プロフィールトップ の順で安全に全件削除を実施。
        """
        def _log(msg: str):
            if logger:
                try:
                    logger(msg)
                    return
                except Exception:
                    pass
            print(msg, flush=True)

        clean_own = normalize_screen_name(own_account_id or self.current_account_id).lower()
        if not clean_own:
            return {"deleted_count": 0, "deleted_reposts": 0, "failed_count": 0}

        page = self.ensure_page()
        self.activate_window()

        deleted_count = 0
        deleted_reposts = 0
        failed_keys = set()

        scan_tabs = [
            ("返信・ポスト一覧(/with_replies)", f"https://x.com/{clean_own}/with_replies"),
            ("プロフィールポスト一覧", f"https://x.com/{clean_own}"),
        ]

        for tab_label, tab_url in scan_tabs:
            if stop_checker:
                stop_checker()
            if pause_checker:
                pause_checker()

            _log(f"🧹 [全削除スキャン] @{clean_own} の{tab_label}を開いています: {tab_url}")
            try:
                page.goto(tab_url, timeout=35000, wait_until="domcontentloaded")
                time.sleep(random.uniform(2.0, 3.0))
                self._wait_for_page_render_or_reload(
                    tab_url,
                    'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
                    page_label=tab_label,
                    wait_sec=10.0,
                    max_reloads=1,
                    empty_text_markers=("ポストはありません", "No posts yet", "haven't posted", "まだポスト"),
                    verify_url=True,
                )
            except Exception as ge:
                _log(f"   ⚠️ {tab_label} 読込警告: {ge}")
                continue

            if not self._is_expected_page_url(page.url, tab_url):
                _log(f"   ⚠️ {tab_label} へ遷移できなかったためスキップ (現在URL: {page.url})")
                continue

            no_action_scrolls = 0
            tab_ops = 0
            while tab_ops < max_deletes_per_tab:
                if stop_checker:
                    stop_checker()
                if pause_checker:
                    pause_checker()

                if not self._is_expected_page_url(page.url, tab_url):
                    break

                articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]')
                if articles.count() == 0:
                    articles = page.locator('main[role="main"] article[data-testid="tweet"]')
                art_cnt = articles.count()
                if art_cnt == 0:
                    break

                acted_this_pass = False
                for idx in range(min(art_cnt, 12)):
                    art = articles.nth(idx)
                    try:
                        author = self._get_tweet_author_handle(art)
                        cand_url = self._extract_tweet_url_from_article(art)
                        cand_tid = self._extract_tweet_id(cand_url)
                        art_key = cand_tid or f"{author}:{idx}"
                    except Exception:
                        continue

                    if art_key in failed_keys:
                        continue

                    # 1. 他人のポストを自分がリポスト（RT）している場合はリポスト取消
                    if author and author != clean_own:
                        try:
                            social_el = art.locator('[data-testid="socialContext"]')
                            social_txt = social_el.first.inner_text().strip() if social_el.count() > 0 else ""
                            is_own_repost = any(k in social_txt for k in ("リポスト", "リツイート", "Reposted", "Retweeted", "You reposted"))
                            unrt_btn = art.locator('button[data-testid="unretweet"], div[data-testid="unretweet"]')
                            if is_own_repost and unrt_btn.count() > 0 and unrt_btn.first.is_visible():
                                unrt_btn.first.scroll_into_view_if_needed(timeout=2500)
                                time.sleep(0.25)
                                unrt_btn.first.click(force=True)
                                time.sleep(0.6)
                                conf_rt = page.locator('[data-testid="unretweetConfirm"]')
                                if conf_rt.count() > 0 and conf_rt.first.is_visible():
                                    conf_rt.first.click(force=True)
                                    time.sleep(random.uniform(1.0, 1.8))
                                    deleted_reposts += 1
                                    tab_ops += 1
                                    acted_this_pass = True
                                    break
                        except Exception:
                            pass
                        continue

                    # 2. 自分自身のポスト・リプライを削除
                    if author == clean_own:
                        ok, _det = self._delete_own_tweet_article(page, art, clean_own)
                        if ok:
                            deleted_count += 1
                            tab_ops += 1
                            acted_this_pass = True
                            if (deleted_count + deleted_reposts) % 5 == 0:
                                _log(f"   🧹 全削除進行中... (削除: {deleted_count}件 / リポスト解除: {deleted_reposts}件)")
                            time.sleep(random.uniform(0.7, 1.4))
                            break
                        else:
                            failed_keys.add(art_key)

                if acted_this_pass:
                    no_action_scrolls = 0
                    continue

                no_action_scrolls += 1
                if no_action_scrolls >= 3:
                    break
                try:
                    page.mouse.wheel(0, 950)
                    time.sleep(random.uniform(1.1, 1.8))
                except Exception:
                    break

        _log(f"   ✅ [全削除完了] @{clean_own} 削除済みポスト/リプライ: {deleted_count}件 / リポスト解除: {deleted_reposts}件")
        return {
            "deleted_count": deleted_count,
            "deleted_reposts": deleted_reposts,
            "failed_count": len(failed_keys),
        }

    def publish_post(self, post_text: str) -> tuple[str, str]:
        """
        ログイン中アカウントで通常ポストを1件投稿する（シャドウバン復旧要請ポスト等）。
        戻り値: ('SUCCESS' | 'RATE_LIMITED' | 'FAILED', 詳細)
        """
        clean_post = str(post_text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        if not clean_post:
            return "FAILED", "投稿本文が空です"

        page = self.ensure_page()
        self.activate_window()

        print("📝 通常ポスト作成画面へ移動中 (https://x.com/compose/post)...", flush=True)
        try:
            page.goto("https://x.com/compose/post", timeout=35000, wait_until="domcontentloaded")
            time.sleep(random.uniform(1.8, 2.8))
        except Exception as ge:
            print(f"   ⚠️ ポスト作成画面アクセス通知: {ge}")

        composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')
        if composer.count() == 0:
            try:
                page.goto("https://x.com/home", timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.0)
                new_btn = page.locator('a[data-testid="SideNav_NewTweet_Button"], button[data-testid="SideNav_NewTweet_Button"]')
                if new_btn.count() > 0 and new_btn.first.is_visible():
                    new_btn.first.click(timeout=4000)
                    time.sleep(1.5)
            except Exception:
                pass
            composer = page.locator('div[data-testid="tweetTextarea_0"], div[role="textbox"][data-testid="tweetTextarea_0"]')

        try:
            composer.first.wait_for(timeout=8000)
        except Exception:
            rl = self.detect_rate_limit_warning(page)
            if rl:
                return "RATE_LIMITED", rl
            return "FAILED", "ポスト入力欄(tweetTextarea_0)の起動に失敗しました"

        typed_ok, resolved_composer = self._prepare_and_type_into_composer(
            page, composer.first, clean_post, action_label="通常ポスト"
        )
        if not typed_ok:
            rl = self.detect_rate_limit_warning(page)
            if rl:
                return "RATE_LIMITED", rl
            return "FAILED", "ポスト入力欄への文字入力に失敗しました"

        time.sleep(random.uniform(0.9, 1.6))

        send_btn = page.locator('button[data-testid="tweetButton"], button[data-testid="tweetButtonInline"]')
        if send_btn.count() > 0 and send_btn.first.is_visible() and send_btn.first.is_enabled():
            s_box = send_btn.first.bounding_box()
            if s_box:
                self.bezier_mouse_move(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
                time.sleep(random.uniform(0.35, 0.7))
                page.mouse.click(s_box["x"] + s_box["width"] / 2, s_box["y"] + s_box["height"] / 2)
            else:
                send_btn.first.click()
        elif self._is_composer_still_focused(resolved_composer):
            page.keyboard.press("Control+Enter")
        else:
            rl = self.detect_rate_limit_warning(page)
            if rl:
                return "RATE_LIMITED", rl
            return "FAILED", "ポスト送信ボタンが見つかりません"

        self._capture_created_post_url_after_submit(
            page,
            target_url="",
            sent_text=clean_post,
            wait_sec=random.uniform(2.8, 4.2),
        )
        rl_post = self.detect_rate_limit_warning(page)
        if rl_post:
            return "RATE_LIMITED", rl_post
        return "SUCCESS", "通常ポスト投稿完了"

    def bezier_mouse_move(self, end_x: float, end_y: float, steps: int = 25):
        """
        3次ベジェ曲線を用いた人間らしいマウス移動
        直線ではなく自然な曲率と微細なジッターを伴う
        """
        page = self.ensure_page()
        start_x = random.uniform(300, 600)
        start_y = random.uniform(300, 500)

        ctrl1_x = start_x + (end_x - start_x) * random.uniform(0.2, 0.4) + random.uniform(-40, 40)
        ctrl1_y = start_y + (end_y - start_y) * random.uniform(0.1, 0.3) + random.uniform(-40, 40)

        ctrl2_x = start_x + (end_x - start_x) * random.uniform(0.6, 0.8) + random.uniform(-30, 30)
        ctrl2_y = start_y + (end_y - start_y) * random.uniform(0.7, 0.9) + random.uniform(-30, 30)

        for i in range(steps + 1):
            t = i / steps
            x = (1 - t)**3 * start_x + 3 * (1 - t)**2 * t * ctrl1_x + 3 * (1 - t) * t**2 * ctrl2_x + t**3 * end_x
            y = (1 - t)**3 * start_y + 3 * (1 - t)**2 * t * ctrl1_y + 3 * (1 - t) * t**2 * ctrl2_y + t**3 * end_y
            
            x += random.uniform(-1.5, 1.5)
            y += random.uniform(-1.5, 1.5)

            try:
                page.mouse.move(x, y)
            except Exception:
                pass
            time.sleep(random.uniform(0.008, 0.025))

    def _resolve_editable_locator(self, page, cand):
        """ラッパーdivを掴んだ場合でも内部の実際の入力要素(textarea / input / contenteditable / Shadow DOM)へ解決して返す"""
        if cand is None or page is None:
            return cand
        try:
            resolved = bool(
                cand.evaluate(
                    """(node) => {
                        if (!node) return false;
                        document.querySelectorAll('[data-xauto-dm-target]').forEach((el) => el.removeAttribute('data-xauto-dm-target'));
                        const isTrulyEditable = (el) => {
                            if (!el) return false;
                            const tag = (el.tagName || '').toLowerCase();
                            if (tag === 'textarea') return true;
                            if (tag === 'input') {
                                const t = (el.getAttribute('type') || 'text').toLowerCase();
                                return !['button','submit','reset','checkbox','radio','file','hidden','image','search'].includes(t);
                            }
                            if (el.isContentEditable) return true;
                            const ce = (el.getAttribute('contenteditable') || '').toLowerCase();
                            return ce === 'true' || ce === 'plaintext-only' || ce === '';
                        };
                        let target = null;
                        if (isTrulyEditable(node)) {
                            target = node;
                        } else {
                            const roots = [];
                            if (node.querySelectorAll) roots.push(node);
                            if (node.shadowRoot && node.shadowRoot.querySelectorAll) roots.push(node.shadowRoot);
                            for (const root of roots) {
                                const inners = root.querySelectorAll('textarea, input, [contenteditable]:not([contenteditable="false"]), [role="textbox"]');
                                for (const el of inners) {
                                    if (!isTrulyEditable(el)) continue;
                                    const r = el.getBoundingClientRect ? el.getBoundingClientRect() : null;
                                    if (r && r.width >= 60 && r.height >= 14) {
                                        target = el;
                                        break;
                                    }
                                }
                                if (target) break;
                            }
                        }
                        if (!target) return false;
                        target.setAttribute('data-xauto-dm-target', '1');
                        return true;
                    }"""
                )
            )
            if resolved:
                stamped = page.locator('[data-xauto-dm-target="1"]')
                if stamped.count() > 0:
                    return stamped.first
        except Exception:
            pass
        return cand

    def _is_composer_still_focused(self, composer_locator) -> bool:
        """入力欄に現在もフォーカスが残っているか（検索誤爆/Control+Enter誤送信防止用）を確認"""
        if composer_locator is None:
            return False
        try:
            return bool(
                composer_locator.evaluate(
                    """(node) => {
                        const curPath = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
                        if (curPath.includes('/explore') || curPath.startsWith('/search')) return false;
                        let ae = document.activeElement;
                        while (ae && ae.shadowRoot && ae.shadowRoot.activeElement) {
                            ae = ae.shadowRoot.activeElement;
                        }
                        return !!(node && ae && ae !== document.body && ae !== document.documentElement && (ae === node || node.contains(ae) || ae.contains(node)));
                    }"""
                )
            )
        except Exception:
            return False

    def _prepare_and_type_into_composer(self, page, composer_locator, text: str, action_label: str = "入力欄") -> tuple[bool, object]:
        """リプライ/引用RT等のコンポーザーを厳密編集ノードへ解決→アクティブ化→短落ち着き待機→verify_focus+1文字プローブ付き入力"""
        resolved = self._resolve_editable_locator(page, composer_locator)
        self.activate_window(force=True)
        time.sleep(0.28)
        cur_u = str(getattr(page, "url", "") or "").lower()
        if "/explore" in cur_u or cur_u.split("?")[0].rstrip("/").endswith("/search"):
            print(f"   ⚠️ [フォーカス診断] {action_label}入力前に検索画面へ遷移済みのため中断 (url={cur_u[:60]})", flush=True)
            return False, resolved
        try:
            c_box = resolved.bounding_box(timeout=3500)
        except Exception:
            c_box = None
        if c_box and c_box.get("width", 0) > 0 and c_box.get("height", 0) > 0:
            click_x = c_box["x"] + max(20.0, min(c_box["width"] * 0.5, c_box["width"] - 20.0))
            click_y = c_box["y"] + c_box["height"] / 2
            self.bezier_mouse_move(click_x, click_y)
            page.mouse.click(click_x, click_y)
            time.sleep(0.32)
        else:
            try:
                resolved.click(timeout=3500)
                time.sleep(0.32)
            except Exception:
                pass
        typed_ok = self.human_type(resolved, text, verify_focus=True)
        return typed_ok, resolved

    def input_message_safely(self, composer_locator, text: str, verify_focus: bool = True) -> bool:
        """
        Twitter(X)のcontenteditable入力欄 (Draft.js / Lexical) への人間らしいタイピング入力
        - コピペ（ClipboardEvent / 一括insert_text）を使わず、human_type で1文字ずつ挿入
        - 途中送信（誤Enter）を完全防止（改行はShift+Enterで安全に挿入）
        """
        clean_text = str(text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        if not clean_text:
            return True
        ok = self.human_type(composer_locator, clean_text, verify_focus=verify_focus)
        if ok:
            time.sleep(random.uniform(0.4, 0.9))
        return ok

    def human_type(self, locator, text: str, verify_focus: bool = False) -> bool:
        """
        人間らしいタイピング:
        - ターゲット要素の自然なクリック＆フォーカス
        - shortcut誤爆（g+eで/explore、/で検索欄移動など）を防ぐため 1文字ずつの keyboard.insert_text を優先使用
        - verify_focus=True の場合、入力前1文字目プローブでライブDOM反映を実測し、未反応なら再フォーカス/keyboard.typeへ安全切替、
          検索欄への誤入力や X ショートカット誤爆（ページ遷移）を防止
        - 1文字ごとの打鍵間隔ゆらぎ + たまに入る呼吸/思考の間
        - 句読点（、。！？）やスペース・改行（Shift+Enter）での自然な小休止
        - 入力後の文字欠落チェック（欠落時のみ別入力方式で1文字ずつ再入力、コピペ不使用）
        """
        clean_text = str(text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
        if not clean_text:
            return True

        page = self.ensure_page()

        def _is_search_focused() -> bool:
            if locator is None:
                return False
            try:
                return bool(
                    locator.evaluate(
                        """() => {
                            let ae = document.activeElement;
                            while (ae && ae.shadowRoot && ae.shadowRoot.activeElement) {
                                ae = ae.shadowRoot.activeElement;
                            }
                            const p = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
                            if (p.includes('/explore') || p.startsWith('/search')) return true;
                            if (!ae || ae === document.body || ae === document.documentElement) return false;
                            const aeMeta = [
                                ae.getAttribute ? (ae.getAttribute('data-testid') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('aria-label') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('placeholder') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('name') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('type') || '') : ''
                            ].join(' ').toLowerCase();
                            if (/(search|検索|filter|絞り込|lookup|gif|emoji|絵文字)/i.test(aeMeta)) return true;
                            return !!(ae.closest && ae.closest('nav, header, [role="search"], form[role="search"], [data-testid*="search" i], [aria-label*="検索"], [aria-label*="Search" i]'));
                        }"""
                    )
                )
            except Exception:
                return False

        def _is_locator_focused() -> bool:
            if locator is None:
                return True
            try:
                return bool(
                    locator.evaluate(
                        """(node) => {
                            const curPath = (window.location && window.location.pathname ? window.location.pathname : '').toLowerCase();
                            if (curPath.includes('/explore') || curPath.startsWith('/search')) return false;
                            let ae = document.activeElement;
                            while (ae && ae.shadowRoot && ae.shadowRoot.activeElement) {
                                ae = ae.shadowRoot.activeElement;
                            }
                            if (!node || !ae) return false;
                            if (ae === document.body || ae === document.documentElement) return false;
                            const aeMeta = [
                                ae.getAttribute ? (ae.getAttribute('data-testid') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('aria-label') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('placeholder') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('name') || '') : '',
                                ae.getAttribute ? (ae.getAttribute('type') || '') : ''
                            ].join(' ').toLowerCase();
                            if (/(search|検索|filter|絞り込|lookup|gif|emoji|絵文字)/i.test(aeMeta)) return false;
                            if (ae.closest && ae.closest('nav, header, [role="search"], form[role="search"], [data-testid*="search" i], [aria-label*="検索"], [aria-label*="Search" i]')) return false;
                            const tag = (ae.tagName || '').toLowerCase();
                            const inpType = (ae.getAttribute ? (ae.getAttribute('type') || 'text') : 'text').toLowerCase();
                            const isInpText = (tag === 'input') && !['button','submit','reset','checkbox','radio','file','hidden','image','search'].includes(inpType);
                            const ceAttr = ae.getAttribute ? (ae.getAttribute('contenteditable') || '').toLowerCase() : '';
                            const isEditable = (tag === 'textarea') || isInpText || !!ae.isContentEditable || ceAttr === 'true' || ceAttr === 'plaintext-only';
                            if (!isEditable) return false;
                            if (ae === node || node.contains(ae) || ae.contains(node)) return true;
                            if (node.getBoundingClientRect && ae.getBoundingClientRect) {
                                const nr = node.getBoundingClientRect();
                                const ar = ae.getBoundingClientRect();
                                if (Math.abs(nr.top - ar.top) < 80 && Math.abs(nr.left - ar.left) < 120) {
                                    return true;
                                }
                            }
                            return false;
                        }"""
                    )
                )
            except Exception:
                return False

        def _focus_diag_str() -> str:
            if locator is None:
                return ""
            try:
                return str(
                    locator.evaluate(
                        """(node) => {
                            let ae = document.activeElement;
                            while (ae && ae.shadowRoot && ae.shadowRoot.activeElement) {
                                ae = ae.shadowRoot.activeElement;
                            }
                            const aeTag = ae ? (ae.tagName || '') : 'none';
                            const aePh = ae && ae.getAttribute ? (ae.getAttribute('placeholder') || ae.getAttribute('aria-label') || ae.getAttribute('data-testid') || '') : '';
                            const aeCe = ae ? (ae.isContentEditable ? 'ce' : '') : '';
                            const nTag = node ? (node.tagName || '') : 'none';
                            const nPh = node && node.getAttribute ? (node.getAttribute('placeholder') || node.getAttribute('aria-label') || node.getAttribute('data-testid') || '') : '';
                            return `hasFocus=${document.hasFocus()} path=${window.location.pathname} target=${nTag}[${nPh.slice(0, 20)}] active=${aeTag}${aeCe}[${aePh.slice(0, 20)}]`;
                        }"""
                    )
                )
            except Exception:
                return ""

        def _read_target_text():
            if locator is None:
                return None
            try:
                val = locator.evaluate(
                    """(node) => {
                        if (!node) return '';
                        const readEl = (el) => {
                            if (!el) return '';
                            if (typeof el.value === 'string') return el.value;
                            return (el.innerText || el.textContent || '');
                        };
                        let v = readEl(node);
                        if (!v && node.querySelector) {
                            const inp = node.querySelector('textarea, input:not([type="hidden"]), [contenteditable]:not([contenteditable="false"])');
                            if (inp) v = readEl(inp);
                        }
                        return v || '';
                    }"""
                )
                return val if isinstance(val, str) else None
            except Exception:
                return None

        def _did_text_grow(before_s, after_s) -> bool:
            if before_s is None or after_s is None:
                return True
            b_len = len(before_s.replace("\r", "").replace("\n", ""))
            a_len = len(after_s.replace("\r", "").replace("\n", ""))
            return a_len > b_len

        def _focus_target_once():
            if locator is None:
                return
            try:
                locator.scroll_into_view_if_needed(timeout=2000)
            except Exception:
                pass
            focused = False
            try:
                box = locator.bounding_box()
                if box and box.get("width", 0) > 0 and box.get("height", 0) > 0:
                    tx = box["x"] + max(20.0, min(box["width"] * 0.5, box["width"] - 20.0)) + random.uniform(-4.0, 4.0)
                    ty = box["y"] + box["height"] / 2 + random.uniform(-3.0, 3.0)
                    self.bezier_mouse_move(tx, ty)
                    time.sleep(random.uniform(0.08, 0.2))
                    page.mouse.click(tx, ty)
                    focused = True
            except Exception:
                focused = False
            try:
                if not focused:
                    locator.click(force=True, timeout=3000)
                did_inner = False
                try:
                    did_inner = bool(
                        locator.evaluate(
                            """(el) => {
                                if (!el) return false;
                                const isEd = (x) => {
                                    if (!x) return false;
                                    const t = (x.tagName || '').toLowerCase();
                                    if (t === 'textarea' || t === 'input') return true;
                                    if (x.isContentEditable) return true;
                                    const ce = (x.getAttribute && x.getAttribute('contenteditable') || '').toLowerCase();
                                    return ce === 'true' || ce === 'plaintext-only' || ce === '';
                                };
                                let inner = isEd(el)
                                    ? el
                                    : (el.querySelector ? el.querySelector('textarea, input:not([type="hidden"]), [contenteditable]:not([contenteditable="false"])') : null);
                                if (!inner && el.shadowRoot) {
                                    inner = el.shadowRoot.querySelector('textarea, input:not([type="hidden"]), [contenteditable]:not([contenteditable="false"])');
                                }
                                if (!inner) inner = el;
                                try {
                                    window.focus();
                                    if (typeof inner.click === 'function') inner.click();
                                    if (typeof inner.focus === 'function') {
                                        inner.focus({ preventScroll: true });
                                        return true;
                                    }
                                } catch (e) {}
                                return false;
                            }"""
                        )
                    )
                except Exception:
                    did_inner = False
                if not did_inner:
                    locator.focus()
                time.sleep(random.uniform(0.12, 0.25))
            except Exception:
                pass

        if locator is not None:
            if verify_focus:
                self.activate_window(force=True)
            _focus_target_once()
            if verify_focus and not _is_locator_focused():
                if _is_search_focused():
                    print(f"   ⚠️ [フォーカス診断] 検索欄フォーカスのため中止 ({_focus_diag_str()})", flush=True)
                    return False
                self.activate_window(force=True)
                time.sleep(0.35)
                try:
                    locator.click(force=True, timeout=3000)
                except Exception:
                    pass
                _focus_target_once()
                if not _is_locator_focused():
                    diag = _focus_diag_str()
                    if diag:
                        print(f"   ⚠️ [フォーカス診断] {diag}", flush=True)
                    return False

        def _send_single_char(ch: str, use_insert_text: bool = True) -> bool:
            typed_ok = False
            if use_insert_text:
                try:
                    page.keyboard.insert_text(ch)
                    typed_ok = True
                except Exception:
                    typed_ok = False
            if not typed_ok:
                try:
                    page.keyboard.type(ch)
                    typed_ok = True
                except Exception:
                    typed_ok = False
            if not typed_ok and not use_insert_text:
                try:
                    page.keyboard.insert_text(ch)
                    typed_ok = True
                except Exception:
                    typed_ok = False
            return typed_ok

        def _type_chars_humanly(chars: str, use_insert_text: bool = True) -> bool:
            if not chars:
                return True
            total_len = len(clean_text)
            long_text_mode = (total_len >= 50 and len(chars) >= 35)
            burst_speed = random.uniform(0.78, 1.32)
            chars_since_pause = 0
            chars_since_think = 0
            chars_since_focus_check = 0
            next_pause_at = random.randint(10, 24)
            next_think_at = random.randint(40, 75)
            think_pauses_done = 0
            max_think_pauses = min(4, max(1, total_len // 65)) if long_text_mode else 0
            prev_ch = ""

            for ch in chars:
                if verify_focus and (ord(ch) < 128 or chars_since_focus_check >= 4):
                    cur_u_chk = str(getattr(page, "url", "") or "").lower()
                    if "/explore" in cur_u_chk or cur_u_chk.split("?")[0].rstrip("/").endswith("/search"):
                        print(f"   ⚠️ [フォーカス診断] 検索画面へ遷移を検知したためタイピング即中断 (url={cur_u_chk[:60]})", flush=True)
                        return False
                    if not _is_locator_focused():
                        if _is_search_focused():
                            print(f"   ⚠️ [フォーカス診断] 検索欄へフォーカス移動のため即中断 ({_focus_diag_str()})", flush=True)
                            return False
                        self.activate_window(force=True)
                        _focus_target_once()
                        if not _is_locator_focused():
                            diag = _focus_diag_str()
                            if diag:
                                print(f"   ⚠️ [フォーカス診断] 入力中フォーカス喪失 ({diag})", flush=True)
                            return False
                    chars_since_focus_check = 0

                if ch == "\n":
                    # DM/リプライ欄などで単なるEnterは途中送信になるため、必ずShift+Enterで改行
                    page.keyboard.press("Shift+Enter")
                    if prev_ch == "\n" or (long_text_mode and chars_since_think >= 25):
                        time.sleep(random.uniform(0.55, 1.25))
                    else:
                        time.sleep(random.uniform(0.32, 0.65))
                    chars_since_pause = 0
                    chars_since_focus_check = 0
                    prev_ch = ch
                    continue

                _send_single_char(ch, use_insert_text=use_insert_text)

                chars_since_pause += 1
                chars_since_think += 1
                chars_since_focus_check += 1

                is_clause_break = ch in ["、", ",", "，", "。", ".", "!", "?", "！", "？", " ", "　"]
                if long_text_mode and think_pauses_done < max_think_pauses and chars_since_think >= next_think_at:
                    if is_clause_break or chars_since_think >= next_think_at + 14:
                        think_sec = random.uniform(1.05, 2.55) if total_len >= 120 else random.uniform(0.85, 2.05)
                        time.sleep(think_sec)
                        chars_since_pause = 0
                        chars_since_think = 0
                        next_think_at = random.randint(45, 85)
                        think_pauses_done += 1
                        burst_speed = random.uniform(0.75, 1.35)
                        chars_since_focus_check = 99
                        prev_ch = ch
                        continue

                if ch in ["、", ",", "，"]:
                    time.sleep(random.uniform(0.22, 0.48))
                elif ch in ["。", ".", "!", "?", "！", "？"]:
                    time.sleep(random.uniform(0.38, 0.82))
                    chars_since_pause = 0
                elif ch in [" ", "　"]:
                    time.sleep(random.uniform(0.09, 0.22))
                else:
                    delay = random.uniform(0.042, 0.125) * burst_speed
                    if random.random() < 0.04:
                        delay += random.uniform(0.12, 0.28)
                    if chars_since_pause >= next_pause_at:
                        delay += random.uniform(0.16, 0.46)
                        chars_since_pause = 0
                        next_pause_at = random.randint(10, 24)
                        burst_speed = random.uniform(0.78, 1.32)
                    time.sleep(delay)
                prev_ch = ch

            if verify_focus and total_len >= 60:
                time.sleep(random.uniform(0.6, 1.35))
            return True

        # 入力方式はXショートカット(/ や g+e)誤爆しない 1文字ずつ insert_text を標準とし、
        # verify_focus=True 時は1文字目プローブでライブDOM反映を検証した上で残り文字へ進む
        preferred_insert_text = True
        chars_to_type = clean_text

        if verify_focus and locator is not None:
            first_ch = clean_text[0]
            before_probe = _read_target_text()
            if before_probe is not None:
                cur_u_probe = str(getattr(page, "url", "") or "").lower()
                if "/explore" in cur_u_probe or cur_u_probe.split("?")[0].rstrip("/").endswith("/search"):
                    print(f"   ⚠️ [フォーカス診断] プローブ前に検索画面へ遷移済みのため中断 (url={cur_u_probe[:60]})", flush=True)
                    return False

                _send_single_char(first_ch, use_insert_text=True)
                time.sleep(random.uniform(0.10, 0.16))
                after_probe = _read_target_text()

                if not _did_text_grow(before_probe, after_probe):
                    # ウィンドウ/Reactフォーカス未定着の可能性を考慮し短待機後に1回だけ再フォーカス＋再プローブ
                    time.sleep(0.40)
                    after_wait = _read_target_text()
                    if not _did_text_grow(before_probe, after_wait):
                        cur_u_retry = str(getattr(page, "url", "") or "").lower()
                        if "/explore" in cur_u_retry or cur_u_retry.split("?")[0].rstrip("/").endswith("/search") or _is_search_focused():
                            print(f"   ⚠️ [フォーカス診断] プローブ中に検索欄/検索画面を検知したため中断 ({_focus_diag_str()})", flush=True)
                            return False
                        self.activate_window(force=True)
                        _focus_target_once()
                        if not _is_locator_focused():
                            print(f"   ⚠️ [フォーカス診断] 再プローブ前フォーカス喪失 ({_focus_diag_str()})", flush=True)
                            return False

                        _send_single_char(first_ch, use_insert_text=True)
                        time.sleep(0.15)
                        after_retry = _read_target_text()
                        if not _did_text_grow(before_probe, after_retry):
                            # Legacy Draft.js 等で CDP insertText を無視する場合は、厳密フォーカス確認済み下でのみ keyboard.type を1回試す
                            if _is_search_focused() or not _is_locator_focused():
                                print(f"   ⚠️ [フォーカス診断] フォーカス非保持のためtype切替を中止 ({_focus_diag_str()})", flush=True)
                                return False
                            try:
                                page.keyboard.type(first_ch)
                            except Exception:
                                pass
                            time.sleep(0.15)
                            after_type = _read_target_text()
                            if _did_text_grow(before_probe, after_type):
                                preferred_insert_text = False
                                print("   🔄 [入力方式自動最適化] 1文字目プローブで keyboard.type 反映を確認したため継続入力します。", flush=True)
                            else:
                                print(f"   ⚠️ [フォーカス診断] 1文字目テスト入力がDOMへ反映されないため中断 ({_focus_diag_str()})", flush=True)
                                return False

                chars_to_type = clean_text[1:]
                if chars_to_type:
                    time.sleep(random.uniform(0.05, 0.14))

        if not _type_chars_humanly(chars_to_type, use_insert_text=preferred_insert_text):
            return False

        # Draft.js / Lexical 等で文字欠落した場合の救済（コピペではなく1文字ずつ別入力方式で再入力）
        expected_non_nl = len(clean_text.replace("\n", ""))
        if expected_non_nl >= 4:
            cur_val = _read_target_text()
            if not isinstance(cur_val, str) or not cur_val.strip():
                try:
                    cur_val = page.evaluate(
                        "() => { const el = document.activeElement; if (!el) return ''; "
                        "return (typeof el.value === 'string') ? el.value : (el.innerText || el.textContent || ''); }"
                    )
                except Exception:
                    cur_val = None
            if isinstance(cur_val, str):
                cur_non_nl = len(cur_val.replace("\n", "").replace("\r", "").strip())
                if cur_non_nl < expected_non_nl * 0.7:
                    if verify_focus and not _is_locator_focused():
                        if _is_search_focused():
                            return False
                        self.activate_window(force=True)
                        _focus_target_once()
                        if not _is_locator_focused():
                            return False
                    try:
                        page.keyboard.press("Control+A")
                        time.sleep(0.08)
                        page.keyboard.press("Backspace")
                        time.sleep(0.15)
                    except Exception:
                        pass
                    if not _type_chars_humanly(clean_text, use_insert_text=not preferred_insert_text):
                        return False
        return True

    def _is_expected_page_url(self, current_url: str, expected_url: str) -> bool:
        """
        現在表示中の page.url が目的の URL (expected_url) に一致しているか厳格検証する。
        ウォームアップ等で開いていた https://x.com/home のDOMが誤って検索・リプURL等の結果として
        抽出される事故（おすすめ欄の広告/無関係ポスト誤取得）を完全に遮断する。
        """
        import urllib.parse
        if not expected_url:
            return True
        cur_raw = str(current_url or "").strip()
        exp_raw = str(expected_url or "").strip()
        if not cur_raw or cur_raw.startswith("about:"):
            return False
        try:
            pc = urllib.parse.urlparse(cur_raw)
            pe = urllib.parse.urlparse(exp_raw)
            c_host = (pc.netloc or "").lower().replace("www.", "")
            e_host = (pe.netloc or "").lower().replace("www.", "")
            if c_host == "twitter.com":
                c_host = "x.com"
            if e_host == "twitter.com":
                e_host = "x.com"
            if e_host and c_host != e_host:
                return False

            c_path = "/" + (pc.path or "").strip("/").lower()
            e_path = "/" + (pe.path or "").strip("/").lower()

            if e_path == "/home":
                return c_path == "/home"

            # 目的がHOME以外なのにHOMEやログイン・空URLに留まっている場合は厳格にNG
            if c_path in ("/", "/home", "/i/flow/login", "/login", "/account/access", "/i/bookmarks"):
                return False

            if e_path.startswith("/search"):
                if not c_path.startswith("/search"):
                    return False
                eq = urllib.parse.parse_qs(pe.query).get("q", [""])[0].strip()
                cq = urllib.parse.parse_qs(pc.query).get("q", [""])[0].strip()
                if eq and not cq:
                    return False
                return True

            if e_path.startswith("/explore"):
                return c_path.startswith("/explore")

            if e_path.startswith("/i/trending/"):
                return c_path.startswith("/i/trending") or c_path.startswith("/search")

            if "/status/" in e_path:
                sid = e_path.split("/status/")[-1].split("/")[0]
                return bool(sid) and (f"/status/{sid}" in c_path)

            exp_segs = [s for s in e_path.strip("/").split("/") if s]
            cur_segs = [s for s in c_path.strip("/").split("/") if s]
            if not exp_segs or not cur_segs:
                return False
            exp_user = exp_segs[0]
            if exp_user == "i":
                return c_path.startswith("/i/")
            # 関係ないXのシステム画面はすべてNG
            if cur_segs[0] in ("home", "explore", "search", "notifications", "messages", "settings", "compose"):
                return False
            if cur_segs[0] == "i":
                return c_path.startswith("/i/user/")
            if cur_segs[0] != exp_user:
                return False
            return True
        except Exception:
            return False

    def _wait_for_page_render_or_reload(
        self,
        target_url: str,
        ready_selector: str,
        page_label: str = "ページ",
        wait_sec: float = 15.0,
        max_reloads: int = 2,
        empty_text_markers: tuple = (),
        tab_click_texts: list = None,
        abort_check_fn=None,
        verify_url: bool = True,
    ) -> bool:
        """
        XのReact/XHR描画ラグを考慮し、目的URLへの遷移完了と実コンテンツ(ready_selector)が
        実際に表示されるまで待機する。
        表示されない場合（ラグ・白紙・読み込み止まり・旧画面残留・エラー画面）は目的URLへ再遷移して再待機する。
        """
        page = self.ensure_page()
        for attempt in range(max_reloads + 1):
            if attempt > 0:
                print(f"   🔄 [{page_label}] ページ描画または遷移が確認できないため再読み込みします ({attempt}/{max_reloads}回目): {target_url}")
                try:
                    url_matched = (not verify_url) or self._is_expected_page_url(page.url, target_url)
                    retry_btn = page.locator('button[data-testid="empty_state_button_text"], button:has-text("やりなおす"), button:has-text("再読み込み"), button:has-text("再試行"), button:has-text("Retry")')
                    if url_matched and retry_btn.count() > 0 and retry_btn.first.is_visible():
                        retry_btn.first.click(timeout=4000)
                        time.sleep(2.5)
                    elif target_url and ("x.com" in target_url or "twitter.com" in target_url):
                        page.goto(target_url, timeout=40000, wait_until="domcontentloaded")
                        time.sleep(2.5)
                    else:
                        page.reload(timeout=35000, wait_until="domcontentloaded")
                        time.sleep(2.5)
                except Exception as re_e:
                    print(f"   ⚠️ [{page_label}] 再読み込み通知: {re_e}")

            # 目的URLへ遷移がコミットするまで最大4秒待機（旧/home DOM誤検知を完全防止）
            if verify_url and target_url:
                nav_wait_s = time.time()
                while time.time() - nav_wait_s < 4.5:
                    if self._is_expected_page_url(page.url, target_url):
                        break
                    if abort_check_fn:
                        try:
                            if abort_check_fn(page):
                                return False
                        except Exception:
                            pass
                    time.sleep(0.4)
                if not self._is_expected_page_url(page.url, target_url):
                    print(f"   ⚠️ [{page_label}] まだ別ページに留まっています (現在: {page.url} / 期待: {target_url})")
                    continue

            if tab_click_texts:
                tab_wait_s = time.time()
                while time.time() - tab_wait_s < 8.0:
                    try:
                        if verify_url and target_url and not self._is_expected_page_url(page.url, target_url):
                            break
                        if page.locator('a[role="tab"], div[role="tab"]').count() > 0 or page.locator(ready_selector).count() > 0:
                            break
                    except Exception:
                        pass
                    time.sleep(0.8)
                try:
                    tabs = page.locator('a[role="tab"], div[role="tab"]').all()
                    for tab in tabs:
                        try:
                            t_txt = (tab.inner_text() or "").strip()
                            if any(cand.lower() == t_txt.lower() or cand in t_txt for cand in tab_click_texts):
                                sel = (tab.get_attribute("aria-selected") or "").lower()
                                if sel != "true":
                                    tab.click(timeout=4000)
                                    print(f"   👉 タブ「{t_txt}」を選択しました（描画待機中...）")
                                    time.sleep(2.0)
                                else:
                                    print(f"   👉 タブ「{t_txt}」が表示されています")
                                break
                        except Exception:
                            continue
                except Exception:
                    pass

            start_w = time.time()
            while time.time() - start_w < wait_sec:
                if abort_check_fn:
                    try:
                        if abort_check_fn(page):
                            return False
                    except Exception:
                        pass
                url_ok = (not verify_url) or (not target_url) or self._is_expected_page_url(page.url, target_url)
                if not url_ok:
                    if time.time() - start_w >= 4.0:
                        break
                    time.sleep(0.6)
                    continue
                try:
                    if page.locator(ready_selector).count() > 0:
                        time.sleep(0.8)
                        if (not verify_url) or (not target_url) or self._is_expected_page_url(page.url, target_url):
                            return True
                except Exception:
                    pass
                try:
                    retry_btn = page.locator('button[data-testid="empty_state_button_text"], button:has-text("やりなおす"), button:has-text("再読み込み"), button:has-text("Retry")')
                    if retry_btn.count() > 0 and retry_btn.first.is_visible():
                        break
                except Exception:
                    pass
                if empty_text_markers and (time.time() - start_w >= 4.0):
                    try:
                        col = page.locator('div[data-testid="primaryColumn"]')
                        if col.count() > 0:
                            col_txt = col.first.inner_text() or ""
                            if any(mk in col_txt for mk in empty_text_markers) and page.locator('div[role="progressbar"]').count() == 0:
                                return False
                    except Exception:
                        pass
                time.sleep(0.8)

        return False

    def _scroll_timeline_and_wait(
        self,
        page: Page,
        item_selector: str = 'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
        lag_retry: bool = False,
    ) -> None:
        """
        1スクロール分の移動とXHR描画待ちを行う。
        前回スクロールで新規要素が増えなかった場合 (lag_retry=True) は、
        ローディングスピナー (progressbar) や描画ラグの完了を少し長めに待ってから次へ進む。
        """
        before_cnt = 0
        try:
            before_cnt = page.locator(item_selector).count()
        except Exception:
            before_cnt = 0

        if lag_retry:
            try:
                wait_lag_s = time.time()
                while time.time() - wait_lag_s < 2.5:
                    if page.locator(item_selector).count() > before_cnt:
                        return
                    if page.locator('div[role="progressbar"]').count() == 0 and (time.time() - wait_lag_s) >= 1.2:
                        break
                    time.sleep(0.5)
            except Exception:
                pass

        try:
            page.mouse.wheel(0, random.randint(750, 1250))
        except Exception:
            pass
        time.sleep(random.uniform(1.8, 3.0))

        # スクロール直後に読み込み中スピナーが出ていたら最大2.5秒追加待機
        try:
            spin_s = time.time()
            while time.time() - spin_s < 2.5:
                if page.locator(item_selector).count() > before_cnt:
                    break
                if page.locator('div[role="progressbar"]').count() == 0:
                    break
                time.sleep(0.5)
        except Exception:
            pass

    def _ensure_top_tab_on_search(self, page: Page, current_url: str = ""):
        """検索・トレンド画面で「最新」ではなく「話題（Top）」タブが選択されていることを保証し、切替後の描画も待機"""
        try:
            tabs = page.locator('a[role="tab"], div[role="tab"]').all()
            for tab in tabs:
                try:
                    txt = (tab.inner_text() or "").strip()
                    if txt in ["話題", "Top", "話題のポスト"] or txt.lower() in ["top", "popular"]:
                        sel = (tab.get_attribute("aria-selected") or "").lower()
                        if sel != "true":
                            tab.click(timeout=4000)
                            print("   👉 「話題（Top）」タブへ切り替えました（最新ではなく話題のポストを取得・描画待機中）")
                            self._wait_for_page_render_or_reload(
                                current_url or page.url,
                                'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
                                page_label="話題(Top)タブ",
                                wait_sec=10.0,
                                max_reloads=1,
                                empty_text_markers=("検索結果はありません", "No results for"),
                                verify_url=True,
                            )
                        return
                except Exception:
                    continue
        except Exception:
            pass

    def collect_targets_from_search(self, keyword: str, search_type: str = "最新", scroll_limit: int = 5, max_targets: int = 0, should_skip_fn=None, pre_filter_fn=None) -> list[dict]:
        """
        1. 検索キーワードからターゲットをスクロール収集
        - 最新: https://x.com/search?q={keyword}&f=live
        - 話題の検索 / おすすめ: https://x.com/search?q={keyword} (話題のポスト / Topタブ)

        ★ 重要仕様:
        ・検索結果タイムライン (primaryColumn) 内に実際に出てきたツイートの投稿者および【そのツイート自身のURL (tweet_url)】を上から順番に抽出
        ・右サイドバーのおすすめユーザーや @elonmusk 等の無関係な推薦アカウントは一切除外
        ・プロモーション（広告）ツイートは除外
        ・should_skip_fn が指定されている場合、DB登録済み・凍結済みの対象は件数にカウントせずスキップし、完全新規のみで max_targets を収集
        """
        import urllib.parse
        page = self.ensure_page()
        self.activate_window()
        clean_kw = str(keyword or "").strip()
        encoded_kw = urllib.parse.quote(clean_kw)
        is_latest = search_type in ["最新", "live", "Live"]
        if is_latest:
            url = f"https://x.com/search?q={encoded_kw}&f=live"
        else:
            url = f"https://x.com/search?q={encoded_kw}"

        disp_stype = "最新" if is_latest else "話題のポスト(Top)"
        print(f"🔍 検索ページへ移動中 ({disp_stype}): {url}")
        try:
            page.goto(url, timeout=40000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ 検索ページアクセス通知: {ge}")
        time.sleep(2.5)

        print("   ⏳ 検索結果（ツイート）の表示完了を待機中...")
        rendered_ok = self._wait_for_page_render_or_reload(
            url,
            'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
            page_label=f"検索:{clean_kw}",
            wait_sec=15.0,
            max_reloads=2,
            empty_text_markers=("検索結果はありません", "No results for"),
            verify_url=True,
        )

        if not self._is_expected_page_url(page.url, url):
            print(f"   🚫 [誤抽出防止] 検索ページ ({url}) へ遷移できなかったため抽出を中止します (現在URL: {page.url})")
            return []

        if not is_latest:
            self._ensure_top_tab_on_search(page, url)
            if not self._is_expected_page_url(page.url, url):
                print(f"   🚫 [誤抽出防止] 話題タブ切替後に検索ページから外れたため抽出を中止します (現在URL: {page.url})")
                return []

        if not rendered_ok and page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').count() == 0:
            print(f"   ℹ️ 検索結果が0件または未表示のため終了します ({clean_kw})")
            return []

        try:
            page.mouse.wheel(0, 300)
            time.sleep(1.0)
        except Exception:
            pass

        discovered = []
        seen_users = set()
        seen_dom = set()
        system_names = {
            "home", "explore", "notifications", "messages", "search", "settings", 
            "i", "privacy", "tos", "help", "support", "x", "twitter", "safety", "verified"
        }
        kw_lower = clean_kw.lower()
        if "elon" not in kw_lower and "musk" not in kw_lower:
            system_names.add("elonmusk")

        has_tried_top_fallback = False
        no_new_dom_scrolls = 0
        total_db_skipped = 0
        total_ng_skipped = 0

        for scroll_idx in range(scroll_limit):
            if not self._is_expected_page_url(page.url, url):
                print(f"   🚫 [誤抽出防止] 収集途中で検索ページ外へ遷移したため抽出を中断します (現在URL: {page.url})")
                break
            # メインタイムライン (primaryColumn) 内のツイートのみを取得（サイドバーやホーム画面要素は完全除外）
            tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').all()
            if not tweet_articles:
                tweet_articles = page.locator('main[role="main"] article[data-testid="tweet"]').all()

            skipped_filter_cnt = 0
            scroll_db_skipped = 0
            scroll_ng_skipped = 0
            dom_before = len(seen_dom)
            for tweet in tweet_articles:
                try:
                    # 通常モード除外: 広告・リポスト・誰かへの返信をスキップし本人の通常ポストのみ対象
                    t_info = self._inspect_tweet_article(tweet)
                    if t_info["is_ad"] or t_info["is_repost"] or t_info["is_reply"]:
                        skipped_filter_cnt += 1
                        continue

                    # ツイート投稿者のリンク抽出（複数戦略: User-Name > Tweet-User-Avatar > 内部プロフィールリンク）
                    links = []
                    user_box = tweet.locator('div[data-testid="User-Name"]')
                    if user_box.count() > 0:
                        links = user_box.locator('a[role="link"]').all()
                    if not links:
                        avatar_box = tweet.locator('div[data-testid="Tweet-User-Avatar"]')
                        if avatar_box.count() > 0:
                            links = avatar_box.locator('a[role="link"]').all()
                    if not links:
                        links = tweet.locator('a[role="link"][href^="/"]').all()

                    clean_u = ""
                    for link in links:
                        href = link.get_attribute("href")
                        if href and href.startswith("/") and not href.startswith("/i/") and "/status/" not in href and "/search" not in href and "/hashtag/" not in href:
                            username = href.strip("/").split("/")[0].split("?")[0]
                            cand_u = normalize_screen_name(username)
                            if cand_u and cand_u.lower() not in system_names:
                                clean_u = cand_u
                                break
                    if not clean_u or clean_u.lower() in seen_users:
                        continue

                    # ★ ユーザー要件対応: 取得したツイート自身のパーマリンクURL抽出
                    tweet_url = ""
                    try:
                        time_els = tweet.locator('time')
                        if time_els.count() > 0:
                            parent_a = time_els.first.locator('xpath=ancestor::a[contains(@href, "/status/")]')
                            if parent_a.count() > 0:
                                th = parent_a.first.get_attribute("href")
                                if th and "/status/" in th:
                                    clean_th = th.split("?")[0].split("#")[0]
                                    tweet_url = f"https://x.com{clean_th}" if clean_th.startswith("/") else clean_th
                        if not tweet_url and user_box.count() > 0:
                            for sl in user_box.locator('a[href*="/status/"]').all():
                                sh = sl.get_attribute("href")
                                if sh and "/status/" in sh:
                                    clean_sh = sh.split("?")[0].split("#")[0]
                                    tweet_url = f"https://x.com{clean_sh}" if clean_sh.startswith("/") else clean_sh
                                    break
                        if not tweet_url:
                            for sl in tweet.locator('a[href*="/status/"]').all():
                                sh = sl.get_attribute("href")
                                if sh and "/status/" in sh and not any(ex in sh for ex in ["/analytics", "/photo/", "/video/"]):
                                    clean_sh = sh.split("?")[0].split("#")[0]
                                    tweet_url = f"https://x.com{clean_sh}" if clean_sh.startswith("/") else clean_sh
                                    break
                    except Exception:
                        pass

                    dom_key = (tweet_url or clean_u).lower()
                    if dom_key in seen_dom:
                        continue
                    seen_dom.add(dom_key)

                    if should_skip_fn and should_skip_fn(clean_u, tweet_url):
                        scroll_db_skipped += 1
                        total_db_skipped += 1
                        continue

                    disp_name = ""
                    if user_box.count() > 0:
                        try:
                            ub_text = user_box.first.inner_text().strip()
                            ub_lines = [l.strip() for l in ub_text.splitlines() if l.strip()]
                            for l in ub_lines:
                                if l.startswith("@") or l.startswith("·") or l.startswith("・"):
                                    continue
                                if l in ["認証済みアカウント", "認証バッジ", "公式", "Verified account", "Verified"]:
                                    continue
                                disp_name = l
                                break
                        except Exception:
                            pass

                    tweet_text = t_info.get("tweet_text", "")
                    if not tweet_text:
                        try:
                            tt_el = tweet.locator('div[data-testid="tweetText"]')
                            if tt_el.count() > 0:
                                tweet_text = tt_el.first.inner_text().strip()
                        except Exception:
                            pass

                    cand_item = {
                        "screen_name": clean_u,
                        "tweet_url": tweet_url,
                        "display_name": disp_name,
                        "tweet_text": tweet_text,
                        "parent_tweet_text": "",
                        "is_reply": False,
                        "media_info": t_info.get("media_summary", ""),
                        "quoted_text": t_info.get("quoted_text", ""),
                    }
                    if pre_filter_fn and pre_filter_fn(cand_item):
                        scroll_ng_skipped += 1
                        total_ng_skipped += 1
                        continue

                    seen_users.add(clean_u.lower())
                    discovered.append(cand_item)
                    if max_targets > 0 and len(discovered) >= max_targets:
                        break
                except Exception:
                    continue

            skip_notes = []
            if skipped_filter_cnt > 0:
                skip_notes.append(f"リプライ/リポスト/広告 {skipped_filter_cnt}件除外")
            if scroll_db_skipped > 0:
                skip_notes.append(f"DB登録済・不可 {scroll_db_skipped}件スキップ")
            if scroll_ng_skipped > 0:
                skip_notes.append(f"NGワード除外 {scroll_ng_skipped}件")
            skip_note = f" ({' / '.join(skip_notes)})" if skip_notes else ""
            print(f"   スクロール [{scroll_idx + 1}/{scroll_limit}]: 新規ターゲット {len(discovered)} 件抽出 (上から順){skip_note}")
            if max_targets > 0 and len(discovered) >= max_targets:
                print(f"   🎯 Excel「ターゲット件数」上限 ({max_targets} 件・完全新規) に達したため、収集を完了します。")
                break

            if len(seen_dom) == dom_before:
                no_new_dom_scrolls += 1
                if no_new_dom_scrolls >= 3:
                    print(f"   ℹ️ これ以上新しいポストが読み込まれないため、検索収集を終了します (新規 {len(discovered)}件 / DBスキップ累計 {total_db_skipped}件)。")
                    break
            else:
                no_new_dom_scrolls = 0

            # もし「最新」タブで2回スクロールしても0件かつDBスキップも0件の場合、Top (おすすめ) 検索へ自動切り替え
            if not has_tried_top_fallback and scroll_idx >= 1 and len(discovered) == 0 and total_db_skipped == 0 and search_type in ["最新", "live", "Live"]:
                has_tried_top_fallback = True
                top_url = f"https://x.com/search?q={encoded_kw}"
                print(f"   ℹ️ 最新タブで0件のため、Top (おすすめ) 検索タブ ({top_url}) へ切り替えて探索します...")
                try:
                    page.goto(top_url, timeout=30000, wait_until="domcontentloaded")
                    time.sleep(2.5)
                    self._wait_for_page_render_or_reload(
                        top_url,
                        'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
                        page_label=f"検索(Top):{clean_kw}",
                        wait_sec=10.0,
                        max_reloads=1,
                        empty_text_markers=("検索結果はありません", "No results for"),
                        verify_url=True,
                    )
                    if not self._is_expected_page_url(page.url, top_url):
                        print(f"   🚫 [誤抽出防止] Top検索への切替先URL不一致のため中断します (現在URL: {page.url})")
                        break
                    url = top_url
                except Exception:
                    break
                continue

            self._scroll_timeline_and_wait(page, lag_retry=(len(seen_dom) == dom_before))

        return discovered[:max_targets] if max_targets > 0 else discovered

    def _extract_reply_to_handles_from_article(self, tweet, owner_user: str = "", system_names: set = None) -> list[str]:
        """
        リプライツイート <article> 内の「返信先: @usernameさん / Replying to @username」領域から
        返信先ユーザーID（@なし・順序維持・重複除外）を抽出する。
        元ポストが削除・非表示で親ツイートカードがDOM上に描画されない場合の救済用。
        """
        sys_set = {str(s).lower() for s in (system_names or set())}
        owner_low = (owner_user or "").strip().lstrip("@").lower()
        handles = []
        seen_h = set()
        try:
            raw_hrefs = tweet.evaluate("""
                (article) => {
                    const results = [];
                    const nodes = Array.from(article.querySelectorAll('div, span'));
                    for (const el of nodes) {
                        if (el.closest('[data-testid="tweetText"], [data-testid="User-Name"], [data-testid="card.wrapper"]')) continue;
                        if (el.querySelector('[data-testid="tweetText"], [data-testid="User-Name"], [data-testid="card.wrapper"], time')) continue;
                        const rl = el.closest('div[role="link"]');
                        if (rl && article.contains(rl)) continue;
                        const txt = (el.innerText || '').trim();
                        if (!txt || txt.length > 250) continue;
                        if (!/^(返信先\\s*[:：]?|Replying\\s+to\\b)/i.test(txt)) continue;
                        const links = Array.from(el.querySelectorAll('a[href]'));
                        for (const a of links) {
                            results.push({
                                href: a.getAttribute('href') || '',
                                text: (a.innerText || '').trim()
                            });
                        }
                    }
                    return results;
                }
            """)
            for item in (raw_hrefs or []):
                if not isinstance(item, dict):
                    continue
                href = str(item.get("href") or "").strip()
                ltxt = str(item.get("text") or "").strip()
                cand = ""
                if href:
                    path = href
                    if path.startswith("https://x.com/"):
                        path = path[len("https://x.com"):]
                    elif path.startswith("https://twitter.com/"):
                        path = path[len("https://twitter.com"):]
                    if (
                        path.startswith("/")
                        and not path.startswith("/i/")
                        and "/status/" not in path
                        and not path.startswith("/search")
                        and not path.startswith("/hashtag")
                    ):
                        seg = path.strip("/").split("/")[0].split("?")[0].split("#")[0]
                        cand = normalize_screen_name(seg)
                if not cand and ltxt.startswith("@"):
                    cand = normalize_screen_name(ltxt)
                if not cand:
                    continue
                low = cand.lower()
                if low == owner_low or low in sys_set or low in seen_h:
                    continue
                seen_h.add(low)
                handles.append(cand)
        except Exception:
            pass
        return handles

    def collect_targets_from_replies(
        self,
        replies_url: str,
        scroll_limit: int = 5,
        max_targets: int = 0,
        should_skip_fn=None,
        exclude_owner: bool = True,
        out_parent_candidates: list = None,
        include_reply_to_mentions: bool = False,
        pre_filter_fn=None,
    ) -> list[dict]:
        """
        2. リプライURLからターゲットをスクロール収集 (例: https://x.com/tplt0rN3nM15069/with_replies)
        - /with_replies URL の場合（exclude_owner=True）: 登録アカウント本人（返信主側）は除外し、親ポスト側（@ririka__hana 等）のみを抽出
        - include_reply_to_mentions=True の場合（DM/フォロー等プロフィール遷移アクション）:
          親ポストが削除/非表示で本人リプライの「返信先: @〇〇さん」だけが残っている場合も @〇〇 をターゲットとして救済抽出
        - out_parent_candidates が渡された場合: ホップ用の親ポストURL候補（DBスキップ済み含む）を順序付きで追記
        """
        page = self.ensure_page()
        self.activate_window()
        self.last_unavailable_reason = ""
        print(f"💬 リプライURLへアクセス中: {replies_url}")
        try:
            page.goto(replies_url, timeout=35000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ リプライページアクセス通知: {ge}")

        # リプライツイートの描画完了を待機（未描画時は最大2回リロード・凍結/存在しないアカウントは即終了）
        print("   ⏳ リプライ一覧の表示完了を待機中...")
        aborted_unavail = {"reason": ""}

        def _check_reply_unavail(p):
            r = self._detect_unavailable_account_reason(p)
            if r:
                aborted_unavail["reason"] = r
                return True
            return False

        rendered_rep_ok = self._wait_for_page_render_or_reload(
            replies_url,
            'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
            page_label="リプライ一覧",
            wait_sec=14.0,
            max_reloads=2,
            abort_check_fn=_check_reply_unavail,
            verify_url=True,
        )
        if aborted_unavail["reason"]:
            self.last_unavailable_reason = aborted_unavail["reason"]
            print(f"   🚫 リプライ一覧ページ利用不可のためスキップ: {aborted_unavail['reason']} ({replies_url})")
            return []
        if not self._is_expected_page_url(page.url, replies_url):
            print(f"   🚫 [誤抽出防止] リプライURL ({replies_url}) へ遷移できなかったため抽出を中止します (現在URL: {page.url})")
            return []
        if not rendered_rep_ok and page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').count() == 0:
            print(f"   ℹ️ リプライ一覧にツイートが表示されないため終了します ({replies_url})")
            return []

        discovered = []
        seen_users = set()
        seen_db_users = set()
        seen_dom = set()
        system_names = {"home", "explore", "notifications", "messages", "search", "settings", "i", "privacy", "tos", "elonmusk"}

        root_status_id = ""
        root_post_text = ""
        owner_user = normalize_screen_name(replies_url).lower()
        is_profile_replies = "/status/" not in replies_url and bool(owner_user)
        if "/status/" in replies_url:
            root_status_id = replies_url.split("/status/")[-1].split("?")[0].split("/")[0]

        no_new_dom_scrolls = 0
        total_db_skipped = 0
        fallback_owner_status_urls = []

        for scroll_idx in range(scroll_limit):
            if not self._is_expected_page_url(page.url, replies_url):
                print(f"   🚫 [誤抽出防止] 収集途中でリプライURLから外れたため抽出を中断します (現在URL: {page.url})")
                break
            tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').all()
            if not tweet_articles:
                tweet_articles = page.locator('main[role="main"] article[data-testid="tweet"]').all()

            # ステータスURLの場合、最初の親ポスト本文を取得して会話文脈に保持
            if root_status_id and not root_post_text and tweet_articles:
                for cand_t in tweet_articles[:3]:
                    try:
                        if cand_t.locator(f'a[href*="/status/{root_status_id}"] time').count() > 0 or cand_t.locator(f'a[href*="/status/{root_status_id}"]').count() > 0:
                            rt_el = cand_t.locator('div[data-testid="tweetText"]')
                            if rt_el.count() > 0:
                                root_post_text = rt_el.first.inner_text().strip()
                            break
                    except Exception:
                        continue
                if not root_post_text:
                    try:
                        rt_el = tweet_articles[0].locator('div[data-testid="tweetText"]')
                        if rt_el.count() > 0:
                            root_post_text = rt_el.first.inner_text().strip()
                    except Exception:
                        pass

            scroll_db_skipped = 0
            dom_before = len(seen_dom)
            for tweet in tweet_articles:
                try:
                    # 広告・プロモーションツイート（例: おすすめ差し込み広告アカウント）を最優先で完全除外
                    r_info = self._inspect_tweet_article(tweet)
                    if r_info.get("is_ad"):
                        continue

                    user_box = tweet.locator('div[data-testid="User-Name"]')
                    if user_box.count() == 0:
                        continue
                    clean_u = ""
                    for link in user_box.locator('a[role="link"]').all():
                        href = link.get_attribute("href")
                        if href and href.startswith("/") and not href.startswith("/i/") and "/status/" not in href:
                            username = href.strip("/").split("/")[0].split("?")[0]
                            cand_u = normalize_screen_name(username)
                            if cand_u and cand_u.lower() not in system_names:
                                clean_u = cand_u
                                break
                    if not clean_u:
                        continue

                    # ツイートURLを抽出
                    tweet_url = ""
                    try:
                        time_els = tweet.locator('time')
                        if time_els.count() > 0:
                            parent_a = time_els.first.locator('xpath=ancestor::a[contains(@href, "/status/")]')
                            if parent_a.count() > 0:
                                th = parent_a.first.get_attribute("href")
                                if th and "/status/" in th:
                                    clean_th = th.split("?")[0].split("#")[0]
                                    tweet_url = f"https://x.com{clean_th}" if clean_th.startswith("/") else clean_th
                        if not tweet_url:
                            for sl in user_box.locator('a[href*="/status/"]').all():
                                sh = sl.get_attribute("href")
                                if sh and "/status/" in sh:
                                    clean_sh = sh.split("?")[0].split("#")[0]
                                    tweet_url = f"https://x.com{clean_sh}" if clean_sh.startswith("/") else clean_sh
                                    break
                    except Exception:
                        pass

                    # ステータスURL収集時は親ポスト自身をスキップ
                    if root_status_id and tweet_url and f"/status/{root_status_id}" in tweet_url:
                        continue

                    # /with_replies ページ上の「登録アカウント本人（返信側）」のツイートはターゲットから除外（親ポスト側のみ狙う）
                    if exclude_owner and is_profile_replies and clean_u.lower() == owner_user:
                        if out_parent_candidates is not None and tweet_url and tweet_url not in fallback_owner_status_urls:
                            fallback_owner_status_urls.append(tweet_url)
                        if include_reply_to_mentions:
                            owner_dom_key = f"owner_reply:{tweet_url.lower()}" if tweet_url else ""
                            if owner_dom_key and owner_dom_key in seen_dom:
                                continue
                            reply_handles = self._extract_reply_to_handles_from_article(
                                tweet,
                                owner_user=owner_user,
                                system_names=system_names,
                            )
                            if owner_dom_key:
                                seen_dom.add(owner_dom_key)
                            elif reply_handles:
                                fallback_dom_key = f"owner_reply_to:{clean_u.lower()}:{','.join(h.lower() for h in reply_handles)}"
                                if fallback_dom_key in seen_dom:
                                    continue
                                seen_dom.add(fallback_dom_key)
                            for reply_u in reply_handles:
                                r_low = reply_u.lower()
                                if r_low in seen_users or r_low in seen_db_users:
                                    continue
                                if should_skip_fn and should_skip_fn(reply_u, ""):
                                    seen_db_users.add(r_low)
                                    scroll_db_skipped += 1
                                    total_db_skipped += 1
                                    continue
                                cand_item = {
                                    "screen_name": reply_u,
                                    "tweet_url": "",
                                    "display_name": "",
                                    "tweet_text": "",
                                    "parent_tweet_text": "",
                                    "is_reply": False
                                }
                                if pre_filter_fn and pre_filter_fn(cand_item):
                                    seen_db_users.add(r_low)
                                    continue
                                seen_users.add(r_low)
                                discovered.append(cand_item)
                                print(f"   💬 [返信先抽出] 元ポスト非表示/削除のため「返信先」からターゲット抽出: @{reply_u}")
                                if max_targets > 0 and len(discovered) >= max_targets:
                                    break
                            if max_targets > 0 and len(discovered) >= max_targets:
                                break
                        continue

                    dom_key = (tweet_url or clean_u).lower()
                    if dom_key in seen_dom:
                        continue
                    seen_dom.add(dom_key)

                    # ★ 親ポスト側（@ririka__hana 等）のURLを、DBスキップ判定より前にホップ候補として記録
                    if out_parent_candidates is not None and tweet_url and "/status/" in tweet_url:
                        if tweet_url not in out_parent_candidates:
                            out_parent_candidates.append(tweet_url)

                    if clean_u.lower() in seen_users:
                        continue

                    if should_skip_fn and should_skip_fn(clean_u, tweet_url):
                        seen_db_users.add(clean_u.lower())
                        scroll_db_skipped += 1
                        total_db_skipped += 1
                        continue

                    disp_name = ""
                    if user_box.count() > 0:
                        try:
                            ub_text = user_box.first.inner_text().strip()
                            ub_lines = [l.strip() for l in ub_text.splitlines() if l.strip()]
                            for l in ub_lines:
                                if l.startswith("@") or l.startswith("·") or l.startswith("・"):
                                    continue
                                if l in ["認証済みアカウント", "認証バッジ", "公式", "Verified account", "Verified"]:
                                    continue
                                disp_name = l
                                break
                        except Exception:
                            pass

                    tweet_text = r_info.get("tweet_text", "")
                    if not tweet_text:
                        try:
                            tt_el = tweet.locator('div[data-testid="tweetText"]')
                            if tt_el.count() > 0:
                                tweet_text = tt_el.first.inner_text().strip()
                        except Exception:
                            pass

                    cand_item = {
                        "screen_name": clean_u,
                        "tweet_url": tweet_url,
                        "display_name": disp_name,
                        "tweet_text": tweet_text,
                        "parent_tweet_text": root_post_text,
                        "is_reply": False if is_profile_replies else True,
                        "media_info": r_info.get("media_summary", ""),
                        "quoted_text": r_info.get("quoted_text", ""),
                    }
                    if pre_filter_fn and pre_filter_fn(cand_item):
                        seen_db_users.add(clean_u.lower())
                        scroll_db_skipped += 1
                        total_db_skipped += 1
                        continue
                    seen_users.add(clean_u.lower())
                    discovered.append(cand_item)
                    if max_targets > 0 and len(discovered) >= max_targets:
                        break
                except Exception:
                    continue

            db_note = f" (DB登録済・不可 {scroll_db_skipped}件スキップ)" if scroll_db_skipped > 0 else ""
            print(f"   リプライ収集 [{scroll_idx + 1}/{scroll_limit}]: 新規ターゲット {len(discovered)} 件抽出 (親ポスト側のみ){db_note}")
            if max_targets > 0 and len(discovered) >= max_targets:
                print(f"   🎯 Excel「ターゲット件数」上限 ({max_targets} 件・完全新規) に達したため、収集を完了します。")
                break

            if len(seen_dom) == dom_before:
                no_new_dom_scrolls += 1
                if no_new_dom_scrolls >= 3:
                    print(f"   ℹ️ これ以上新しいリプライが読み込まれないため終了します (新規 {len(discovered)}件 / DBスキップ累計 {total_db_skipped}件)。")
                    break
            else:
                no_new_dom_scrolls = 0

            self._scroll_timeline_and_wait(page, lag_retry=(len(seen_dom) == dom_before))

        # もし親ポスト記事が画面上に直列表示されなかったスレッド用フォールバック
        if out_parent_candidates is not None and not out_parent_candidates and fallback_owner_status_urls:
            for fu in fallback_owner_status_urls[:5]:
                if fu not in out_parent_candidates:
                    out_parent_candidates.append(fu)

        return discovered[:max_targets] if max_targets > 0 else discovered

    def collect_repliers_from_parent_post(self, parent_tweet_url: str, exclude_users: set = None, max_candidates: int = 12) -> list[str]:
        """
        親ポストURLを開き、そこにリプライしている別アカウント（次の /with_replies 候補）一覧を上から順に取得
        """
        if not parent_tweet_url or "/status/" not in parent_tweet_url:
            return []
        page = self.ensure_page()
        excluded = {normalize_screen_name(u).lower() for u in (exclude_users or set()) if normalize_screen_name(u)}
        parent_author = normalize_screen_name(parent_tweet_url).lower()
        if parent_author:
            excluded.add(parent_author)
        system_names = {"home", "explore", "notifications", "messages", "search", "settings", "i", "privacy", "tos", "elonmusk"}

        print(f"   🔗 親ポストを開いて別リプライ主を探索中: {parent_tweet_url}")
        try:
            page.goto(parent_tweet_url, timeout=30000, wait_until="domcontentloaded")
        except Exception as e:
            print(f"   ⚠️ 親ポストアクセス警告: {e}")
            return []

        rendered_parent_ok = self._wait_for_page_render_or_reload(
            parent_tweet_url,
            'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
            page_label="親ポスト",
            wait_sec=10.0,
            max_reloads=1,
            verify_url=True,
        )
        if not rendered_parent_ok or not self._is_expected_page_url(page.url, parent_tweet_url):
            return []

        parent_sid = parent_tweet_url.split("/status/")[-1].split("?")[0].split("/")[0]
        candidates = []
        seen_cand = set()

        for scroll_pass in range(2):
            if not self._is_expected_page_url(page.url, parent_tweet_url):
                break
            articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').all()
            if not articles:
                articles = page.locator('main[role="main"] article[data-testid="tweet"]').all()

            for art in articles:
                try:
                    a_info = self._inspect_tweet_article(art)
                    if a_info.get("is_ad"):
                        continue
                    # 親ポスト本体自身（先頭の会話元）はスキップ
                    if parent_sid and art.locator(f'a[href*="/status/{parent_sid}"] time').count() > 0:
                        continue
                    user_box = art.locator('div[data-testid="User-Name"]')
                    if user_box.count() == 0:
                        continue
                    cand_u = ""
                    for link in user_box.locator('a[role="link"]').all():
                        href = link.get_attribute("href")
                        if href and href.startswith("/") and not href.startswith("/i/") and "/status/" not in href:
                            u_raw = href.strip("/").split("/")[0].split("?")[0]
                            cu = normalize_screen_name(u_raw)
                            if cu and cu.lower() not in system_names:
                                cand_u = cu
                                break
                    if not cand_u:
                        continue
                    cu_low = cand_u.lower()
                    if cu_low in excluded or cu_low in seen_cand:
                        continue
                    seen_cand.add(cu_low)
                    candidates.append(cand_u)
                    if len(candidates) >= max_candidates:
                        return candidates
                except Exception:
                    continue

            if scroll_pass == 0:
                try:
                    page.mouse.wheel(0, 750)
                    time.sleep(1.5)
                except Exception:
                    break

        return candidates

    def collect_targets_from_follow(self, follow_url: str, scroll_limit: int = 5, max_targets: int = 0, should_skip_fn=None, pre_filter_fn=None) -> list[dict]:
        """
        3. フォロー・フォロワーURLからターゲットをスクロール収集 (例: https://x.com/dekasegood03/following)
        メインカラム上のユーザーセルのみを上から順に抽出
        """
        page = self.ensure_page()
        self.activate_window()
        print(f"👥 フォロー一覧URLへアクセス中: {follow_url}")
        try:
            page.goto(follow_url, timeout=35000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ フォロー一覧ページアクセス通知: {ge}")
        # フォロー・フォロワー一覧の描画完了を待機（未描画時は最大2回リロード）
        print("   ⏳ フォロー・フォロワー一覧の表示完了を待機中...")
        aborted_follow_unavail = {"reason": ""}

        def _check_follow_unavail(p):
            r = self._detect_unavailable_account_reason(p)
            if r:
                aborted_follow_unavail["reason"] = r
                return True
            return False

        rendered_fol_ok = self._wait_for_page_render_or_reload(
            follow_url,
            'div[data-testid="primaryColumn"] [data-testid="UserCell"]',
            page_label="フォロー一覧",
            wait_sec=14.0,
            max_reloads=2,
            abort_check_fn=_check_follow_unavail,
            verify_url=True,
        )
        if aborted_follow_unavail["reason"]:
            print(f"   🚫 フォロー一覧ページ利用不可のためスキップ: {aborted_follow_unavail['reason']} ({follow_url})")
            return []
        if not self._is_expected_page_url(page.url, follow_url):
            print(f"   🚫 [誤抽出防止] フォロー一覧URL ({follow_url}) へ遷移できなかったため抽出を中止します (現在URL: {page.url})")
            return []
        if not rendered_fol_ok and page.locator('div[data-testid="primaryColumn"] [data-testid="UserCell"]').count() == 0:
            print(f"   ℹ️ フォロー一覧に表示可能なユーザーが見つからないため終了します ({follow_url})")
            return []

        discovered = []
        seen_users = set()
        seen_dom = set()
        system_names = {"home", "explore", "notifications", "messages", "search", "settings", "i", "privacy", "tos", "elonmusk"}
        no_new_dom_scrolls = 0
        total_db_skipped = 0

        for scroll_idx in range(scroll_limit):
            if not self._is_expected_page_url(page.url, follow_url):
                print(f"   🚫 [誤抽出防止] 収集途中でフォロー一覧URLから外れたため抽出を中断します (現在URL: {page.url})")
                break
            user_cells = page.locator('div[data-testid="primaryColumn"] button[data-testid="UserCell"] a, div[data-testid="primaryColumn"] div[data-testid="cellInnerDiv"] a[role="link"]').all()
            if not user_cells:
                user_cells = page.locator('main[role="main"] button[data-testid="UserCell"] a, main[role="main"] div[data-testid="cellInnerDiv"] a[role="link"]').all()

            scroll_db_skipped = 0
            dom_before = len(seen_dom)
            for link in user_cells:
                try:
                    href = link.get_attribute("href")
                    if href and href.startswith("/") and not href.startswith("/i/") and "/status/" not in href:
                        username = href.strip("/").split("/")[0].split("?")[0]
                        clean_u = normalize_screen_name(username)
                        if clean_u and clean_u.lower() not in system_names and clean_u.lower() not in seen_users:
                            u_key = clean_u.lower()
                            if u_key in seen_dom:
                                continue
                            seen_dom.add(u_key)
                            if should_skip_fn and should_skip_fn(clean_u, ""):
                                scroll_db_skipped += 1
                                total_db_skipped += 1
                                continue
                            disp_name = ""
                            bio_snippet = ""
                            try:
                                cell_parent = link.locator('xpath=ancestor::*[@data-testid="UserCell"]')
                                if cell_parent.count() > 0:
                                    ctxt = cell_parent.first.inner_text().strip()
                                    extra_lines = []
                                    for cl in ctxt.splitlines():
                                        cl = cl.strip()
                                        if not cl or cl.startswith("@") or cl in ["フォロー", "フォロー中", "Following", "Follow", "フォローされています", "Follows you", "Click to Follow", "Click to Unfollow"]:
                                            continue
                                        if not disp_name:
                                            disp_name = cl
                                        else:
                                            extra_lines.append(cl)
                                    if extra_lines:
                                        bio_snippet = " / ".join(extra_lines)[:240]
                            except Exception:
                                pass
                            cand_item = {
                                "screen_name": clean_u,
                                "tweet_url": "",
                                "display_name": disp_name,
                                "profile_info": f"自己紹介: {bio_snippet}" if bio_snippet else "",
                            }
                            if pre_filter_fn and pre_filter_fn(cand_item):
                                scroll_db_skipped += 1
                                total_db_skipped += 1
                                continue
                            seen_users.add(u_key)
                            discovered.append(cand_item)
                            if max_targets > 0 and len(discovered) >= max_targets:
                                break
                    if max_targets > 0 and len(discovered) >= max_targets:
                        break
                except Exception:
                    continue

            db_note = f" (DB登録済・不可 {scroll_db_skipped}件スキップ)" if scroll_db_skipped > 0 else ""
            print(f"   フォロー一覧収集 [{scroll_idx + 1}/{scroll_limit}]: 新規ターゲット {len(discovered)} 件抽出 (上から順){db_note}")
            if max_targets > 0 and len(discovered) >= max_targets:
                print(f"   🎯 Excel「ターゲット件数」上限 ({max_targets} 件・完全新規) に達したため、収集を完了します。")
                break

            if len(seen_dom) == dom_before:
                no_new_dom_scrolls += 1
                if no_new_dom_scrolls >= 3:
                    print(f"   ℹ️ これ以上新しいユーザーが読み込まれないため終了します (新規 {len(discovered)}件 / DBスキップ累計 {total_db_skipped}件)。")
                    break
            else:
                no_new_dom_scrolls = 0

            self._scroll_timeline_and_wait(
                page,
                item_selector='div[data-testid="primaryColumn"] [data-testid="UserCell"]',
                lag_retry=(len(seen_dom) == dom_before),
            )

        return discovered[:max_targets] if max_targets > 0 else discovered

    def _extract_tweets_from_current_timeline(
        self,
        page: Page,
        seen: set,
        system_names: set,
        discovered: list,
        max_targets: int = 0,
        should_skip_fn=None,
        seen_dom: set = None,
        skip_stats: dict = None,
        pre_filter_fn=None
    ) -> int:
        """現在表示中のメインタイムラインからツイート投稿者とツイートURLを順番に抽出して discovered に追加"""
        added_count = 0
        dom_set = seen_dom if seen_dom is not None else seen
        tweet_articles = page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').all()
        if not tweet_articles:
            tweet_articles = page.locator('main[role="main"] article[data-testid="tweet"]').all()

        for tweet in tweet_articles:
            try:
                # 通常モード除外: 広告・リポスト・誰かへの返信をスキップし本人の通常ポストのみ対象
                t_info = self._inspect_tweet_article(tweet)
                if t_info["is_ad"] or t_info["is_repost"] or t_info["is_reply"]:
                    continue

                links = []
                user_box = tweet.locator('div[data-testid="User-Name"]')
                if user_box.count() > 0:
                    links = user_box.locator('a[role="link"]').all()
                if not links:
                    avatar_box = tweet.locator('div[data-testid="Tweet-User-Avatar"]')
                    if avatar_box.count() > 0:
                        links = avatar_box.locator('a[role="link"]').all()
                if not links:
                    links = tweet.locator('a[role="link"][href^="/"]').all()

                clean_u = ""
                for link in links:
                    href = link.get_attribute("href")
                    if href and href.startswith("/") and not href.startswith("/i/") and "/status/" not in href and "/search" not in href and "/hashtag/" not in href and "/explore" not in href:
                        username = href.strip("/").split("/")[0].split("?")[0]
                        cand_u = normalize_screen_name(username)
                        if cand_u and cand_u.lower() not in system_names:
                            clean_u = cand_u
                            break
                if not clean_u or clean_u.lower() in seen:
                    continue

                tweet_url = ""
                try:
                    time_els = tweet.locator('time')
                    if time_els.count() > 0:
                        parent_a = time_els.first.locator('xpath=ancestor::a[contains(@href, "/status/")]')
                        if parent_a.count() > 0:
                            th = parent_a.first.get_attribute("href")
                            if th and "/status/" in th:
                                clean_th = th.split("?")[0].split("#")[0]
                                tweet_url = f"https://x.com{clean_th}" if clean_th.startswith("/") else clean_th
                    if not tweet_url and user_box.count() > 0:
                        for sl in user_box.locator('a[href*="/status/"]').all():
                            sh = sl.get_attribute("href")
                            if sh and "/status/" in sh:
                                clean_sh = sh.split("?")[0].split("#")[0]
                                tweet_url = f"https://x.com{clean_sh}" if clean_sh.startswith("/") else clean_sh
                                break
                    if not tweet_url:
                        for sl in tweet.locator('a[href*="/status/"]').all():
                            sh = sl.get_attribute("href")
                            if sh and "/status/" in sh and not any(ex in sh for ex in ["/analytics", "/photo/", "/video/"]):
                                clean_sh = sh.split("?")[0].split("#")[0]
                                tweet_url = f"https://x.com{clean_sh}" if clean_sh.startswith("/") else clean_sh
                                break
                except Exception:
                    pass

                dom_key = (tweet_url or clean_u).lower()
                if dom_key in dom_set:
                    continue
                dom_set.add(dom_key)

                if should_skip_fn and should_skip_fn(clean_u, tweet_url):
                    if skip_stats is not None:
                        skip_stats["db_skipped"] = skip_stats.get("db_skipped", 0) + 1
                    continue

                disp_name = ""
                if user_box.count() > 0:
                    try:
                        ub_text = user_box.first.inner_text().strip()
                        ub_lines = [l.strip() for l in ub_text.splitlines() if l.strip()]
                        for l in ub_lines:
                            if l.startswith("@") or l.startswith("·") or l.startswith("・"):
                                continue
                            if l in ["認証済みアカウント", "認証バッジ", "公式", "Verified account", "Verified"]:
                                continue
                            disp_name = l
                            break
                    except Exception:
                        pass

                tweet_text = t_info.get("tweet_text", "")
                if not tweet_text:
                    try:
                        tt_el = tweet.locator('div[data-testid="tweetText"]')
                        if tt_el.count() > 0:
                            tweet_text = tt_el.first.inner_text().strip()
                    except Exception:
                        pass

                cand_item = {
                    "screen_name": clean_u,
                    "tweet_url": tweet_url,
                    "display_name": disp_name,
                    "tweet_text": tweet_text,
                    "parent_tweet_text": "",
                    "is_reply": False,
                    "media_info": t_info.get("media_summary", ""),
                    "quoted_text": t_info.get("quoted_text", ""),
                }
                if pre_filter_fn and pre_filter_fn(cand_item):
                    if skip_stats is not None:
                        skip_stats["ng_skipped"] = skip_stats.get("ng_skipped", 0) + 1
                    continue

                seen.add(clean_u.lower())
                discovered.append(cand_item)
                added_count += 1
                if max_targets > 0 and len(discovered) >= max_targets:
                    break
            except Exception:
                continue
        return added_count

    def collect_targets_from_home(self, tab_type: str = "おすすめ", scroll_limit: int = 5, max_targets: int = 0, should_skip_fn=None, pre_filter_fn=None) -> list[dict]:
        """
        HOMEタイムライン (おすすめ / フォロー中) からターゲットをスクロール収集
        """
        page = self.ensure_page()
        self.activate_window()
        is_following = any(k in str(tab_type or "").lower() for k in ["フォロー中", "following"])
        tab_label = "HOMEフォロー中" if is_following else "HOMEおすすめ"
        target_tab_texts = ["フォロー中", "Following"] if is_following else ["おすすめ", "For you"]

        print(f"🏠 {tab_label} タイムラインへアクセス中: https://x.com/home")
        try:
            page.goto("https://x.com/home", timeout=40000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ HOMEページアクセス通知: {ge}")
        time.sleep(2.5)

        print(f"   ⏳ {tab_label}の投稿描画完了を待機中...")
        rendered_home_ok = self._wait_for_page_render_or_reload(
            "https://x.com/home",
            'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
            page_label=tab_label,
            wait_sec=14.0,
            max_reloads=2,
            tab_click_texts=target_tab_texts,
            verify_url=True,
        )
        if not rendered_home_ok or not self._is_expected_page_url(page.url, "https://x.com/home"):
            print(f"   🚫 [誤抽出防止] {tab_label} ページへ遷移/描画できなかったため終了します (現在URL: {page.url})")
            return []

        discovered = []
        seen = set()
        seen_dom = set()
        skip_stats = {"db_skipped": 0}
        system_names = {
            "home", "explore", "notifications", "messages", "search", "settings",
            "i", "privacy", "tos", "help", "support", "x", "twitter", "safety", "verified", "elonmusk"
        }
        no_new_dom_scrolls = 0

        for scroll_idx in range(scroll_limit):
            dom_before = len(seen_dom)
            prev_db_skip = skip_stats["db_skipped"]
            self._extract_tweets_from_current_timeline(page, seen, system_names, discovered, max_targets, should_skip_fn=should_skip_fn, seen_dom=seen_dom, skip_stats=skip_stats, pre_filter_fn=pre_filter_fn)
            scroll_db_skipped = skip_stats["db_skipped"] - prev_db_skip
            db_note = f" (DB登録済・不可 {scroll_db_skipped}件スキップ)" if scroll_db_skipped > 0 else ""
            print(f"   {tab_label}収集 [{scroll_idx + 1}/{scroll_limit}]: 新規ターゲット {len(discovered)} 件抽出{db_note}")
            if max_targets > 0 and len(discovered) >= max_targets:
                print(f"   🎯 Excel「ターゲット件数」上限 ({max_targets} 件・完全新規) に達したため、収集を完了します。")
                break
            if len(seen_dom) == dom_before:
                no_new_dom_scrolls += 1
                if no_new_dom_scrolls >= 3:
                    print(f"   ℹ️ これ以上新しいポストが読み込まれないため終了します (新規 {len(discovered)}件 / DBスキップ累計 {skip_stats['db_skipped']}件)。")
                    break
            else:
                no_new_dom_scrolls = 0
            self._scroll_timeline_and_wait(page, lag_retry=(len(seen_dom) == dom_before))

        return discovered[:max_targets] if max_targets > 0 else discovered

    def collect_targets_from_explore(
        self,
        tab_type: str = "トレンド",
        scroll_limit: int = 5,
        max_targets: int = 0,
        should_skip_fn=None,
        last_used_topic: str = "",
        out_used_topics: list = None,
        pre_filter_fn=None,
    ) -> list[dict]:
        """
        話題・探索 (話題を検索 / ニュース / トレンド) からターゲットを収集
        - 話題を検索: https://x.com/explore (「話題を検索 / For you」タブ)
        - ニュース: https://x.com/explore/tabs/news
        - トレンド: https://x.com/explore/tabs/trending
        ★ ワード・トピック候補を毎回ランダムにシャッフルして選択し、最新ではなく「話題のポスト (Top)」を取得
        """
        import re
        import urllib.parse
        page = self.ensure_page()
        self.activate_window()
        t_raw = str(tab_type or "").strip()
        t_lower = t_raw.lower()
        is_for_you = any(k in t_lower for k in ["話題", "for_you", "for you", "foryou"])
        is_news = (not is_for_you) and any(k in t_lower for k in ["ニュース", "news"])

        if is_for_you:
            tab_label = "話題を検索"
            explore_url = "https://x.com/explore"
            target_tab_texts = ["話題を検索", "For you", "For You", "おすすめ"]
        elif is_news:
            tab_label = "ニュース"
            explore_url = "https://x.com/explore/tabs/news"
            target_tab_texts = ["ニュース", "News"]
        else:
            tab_label = "トレンド"
            explore_url = "https://x.com/explore/tabs/trending"
            target_tab_texts = ["トレンド", "Trending"]

        print(f"📰 {tab_label} ページへアクセス中: {explore_url}")
        try:
            page.goto(explore_url, timeout=40000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ {tab_label}ページアクセス通知: {ge}")
        time.sleep(2.5)

        print(f"   ⏳ {tab_label}のトレンド/トピック描画完了を待機中...")
        explore_ready_selector = (
            'div[data-testid="primaryColumn"] div[data-testid="trend"], '
            'div[data-testid="primaryColumn"] article[data-testid="tweet"], '
            'div[data-testid="primaryColumn"] a[href*="/search"], '
            'div[data-testid="primaryColumn"] a[href*="/i/trending/"]'
        )
        rendered_exp_ok = self._wait_for_page_render_or_reload(
            explore_url,
            explore_ready_selector,
            page_label=tab_label,
            wait_sec=15.0,
            max_reloads=2,
            tab_click_texts=target_tab_texts,
            verify_url=True,
        )
        if not self._is_expected_page_url(page.url, explore_url):
            print(f"   🚫 [誤抽出防止] {tab_label}ページ ({explore_url}) へ遷移できなかったため抽出を中止します (現在URL: {page.url})")
            return []
        if not rendered_exp_ok:
            print(f"   ℹ️ {tab_label}ページの描画が確認できないため終了します ({explore_url})")
            return []

        discovered = []
        seen = set()
        seen_dom = set()
        skip_stats = {"db_skipped": 0}
        system_names = {
            "home", "explore", "notifications", "messages", "search", "settings",
            "i", "privacy", "tos", "help", "support", "x", "twitter", "safety", "verified", "elonmusk"
        }

        def _to_top_search_url(raw_href: str) -> str:
            full_u = f"https://x.com{raw_href}" if raw_href.startswith("/") else raw_href
            parsed_u = urllib.parse.urlparse(full_u)
            if "/search" in parsed_u.path:
                qs = urllib.parse.parse_qs(parsed_u.query, keep_blank_values=True)
                qs.pop("f", None)  # f=live等を除外して「話題のポスト (Top)」を取得
                new_q = urllib.parse.urlencode(qs, doseq=True)
                return urllib.parse.urlunparse(parsed_u._replace(query=new_q))
            return full_u

        def _is_explore_metadata_line(ln: str) -> bool:
            s = ln.strip()
            if not s or len(s) < 2:
                return True
            if s.isdigit():
                return True
            meta_exact = {
                "話題を検索", "for you", "おすすめ", "トレンド", "trending", "ニュース", "news",
                "スポーツ", "sports", "エンターテイメント", "entertainment", "さらに表示", "show more",
                "プロモーション", "promoted", "ライブ", "live", "日本のトレンド", "世界のトレンド",
                "おすすめトレンド", "あなたにおすすめのトレンド", "今起きていること", "what's happening",
                "trends for you", "trending in japan", "worldwide trends", "japan trends", "trending now",
            }
            if s.lower() in meta_exact:
                return True
            if re.search(r'(?:^|[・·\s]|の)\s*(?:トレンド|trending|trends|ニュース|news|プロモーション|promoted)\s*$', s, re.I):
                return True
            if re.search(r'^(?:\d+\s*[・·\.]\s*)?(?:trending\s+in\s+|trends\s+for\s+|.+のトレンド|.+のニュース)', s, re.I):
                return True
            if re.search(r'(?:\d+(?:時間|分|日|秒)前|件のポスト|\bposts?\b|^\d+[\s·・\.]*$)', s, re.I):
                return True
            if s.startswith("プロモーション") or s.startswith("Promoted by"):
                return True
            return False

        # 画面を少しスクロールして「話題を検索 / トレンド / ニュース」のワード候補を複数読み込む
        try:
            page.mouse.wheel(0, 500)
            time.sleep(1.2)
        except Exception:
            pass

        candidates = []  # list[(label, url)]
        seen_cand_urls = set()
        seen_cand_labels = set()

        try:
            # 1. primaryColumn内の純粋なトレンド/トピックリンク (/search または /i/trending/) を収集
            # ※ おすすめポスト (article[data-testid="tweet"]) 内のハッシュタグ (#相互フォロー 等) は絶対にワード候補に入れない
            for a_el in page.locator('div[data-testid="primaryColumn"] div[data-testid="cellInnerDiv"] a[href*="/search"], div[data-testid="primaryColumn"] div[data-testid="cellInnerDiv"] a[href*="/i/trending/"], div[data-testid="primaryColumn"] div[data-testid="trend"] a').all():
                try:
                    if a_el.locator('xpath=ancestor::article[@data-testid="tweet"]').count() > 0:
                        continue
                except Exception:
                    pass
                href = a_el.get_attribute("href")
                if href:
                    href_low = href.lower()
                    if ("src=hashtag_click" in href_low or "src=cashtag_click" in href_low):
                        try:
                            if a_el.locator('xpath=ancestor::*[@data-testid="trend"]').count() == 0:
                                continue
                        except Exception:
                            continue
                    top_u = _to_top_search_url(href)
                    lbl = ""
                    raw_text = ""
                    try:
                        raw_text = (a_el.inner_text() or "").strip()
                        lines = [ln.strip() for ln in raw_text.splitlines() if not _is_explore_metadata_line(ln)]
                        lbl = lines[0] if lines else ""
                    except Exception:
                        pass
                    if raw_text and not lbl:
                        continue
                    if lbl.startswith("@"):
                        continue
                    try:
                        parsed_q = urllib.parse.parse_qs(urllib.parse.urlparse(top_u).query).get("q", [""])[0].strip()
                        if parsed_q and (_is_explore_metadata_line(parsed_q) or parsed_q.startswith("@")):
                            continue
                    except Exception:
                        pass
                    lbl_key = lbl.lower() if lbl else ""
                    if top_u not in seen_cand_urls and (not lbl_key or lbl_key not in seen_cand_labels):
                        seen_cand_urls.add(top_u)
                        if lbl_key:
                            seen_cand_labels.add(lbl_key)
                        candidates.append((lbl or top_u, top_u))
                if len(candidates) >= 25:
                    break

            # 2. div[data-testid="trend"] カードのテキストからワードを収集 (<a>がないReactクリックカード対応)
            for tr in page.locator('div[data-testid="primaryColumn"] div[data-testid="trend"]').all():
                t_lines = [ln.strip() for ln in (tr.inner_text() or "").splitlines() if ln.strip()]
                if any(tl.startswith("プロモーション") or tl.startswith("Promoted") for tl in t_lines):
                    continue
                for ln in t_lines:
                    if _is_explore_metadata_line(ln) or ln.startswith("@"):
                        continue
                    top_u = f"https://x.com/search?q={urllib.parse.quote(ln)}"
                    lbl_key = ln.lower()
                    if top_u not in seen_cand_urls and lbl_key not in seen_cand_labels:
                        seen_cand_urls.add(top_u)
                        seen_cand_labels.add(lbl_key)
                        candidates.append((ln, top_u))
                    break
                if len(candidates) >= 25:
                    break

            # 3. 万一まだ候補がない場合 (ニュース等の特殊レイアウト) はcellInnerDiv内の見出し行から抽出
            if not candidates:
                for cell in page.locator('div[data-testid="primaryColumn"] div[data-testid="cellInnerDiv"]').all():
                    if cell.locator('article[data-testid="tweet"]').count() > 0:
                        continue
                    c_lines = [ln.strip() for ln in (cell.inner_text() or "").splitlines() if ln.strip()]
                    for ln in c_lines:
                        if _is_explore_metadata_line(ln) or len(ln) > 60:
                            continue
                        top_u = f"https://x.com/search?q={urllib.parse.quote(ln)}"
                        lbl_key = ln.lower()
                        if top_u not in seen_cand_urls and lbl_key not in seen_cand_labels:
                            seen_cand_urls.add(top_u)
                            seen_cand_labels.add(lbl_key)
                            candidates.append((ln, top_u))
                        break
                    if len(candidates) >= 20:
                        break
        except Exception:
            pass

        if candidates:
            random.shuffle(candidates)
            last_norm = str(last_used_topic or "").strip().lower()
            if last_norm and len(candidates) >= 2:
                front_cands = [c for c in candidates if str(c[0] or "").strip().lower() != last_norm]
                tail_cands = [c for c in candidates if str(c[0] or "").strip().lower() == last_norm]
                if front_cands and tail_cands:
                    candidates = front_cands + tail_cands
                    print(f"   ⏭️ [{tab_label}] 前回実行ワード「{last_used_topic}」を後回しにしました (候補末尾へ移動)")
            max_topics = min(12, len(candidates))
            print(f"   🎲 [{tab_label}] 候補 {len(candidates)}件から検索ワードをランダム選択しました (抽選順先頭: 「{candidates[0][0][:35]}」)")

            first_accessed_lbl = ""
            for idx_u, (cand_lbl, sub_url) in enumerate(candidates[:max_topics], start=1):
                if max_targets > 0 and len(discovered) >= max_targets:
                    break
                if not first_accessed_lbl and cand_lbl:
                    first_accessed_lbl = str(cand_lbl).strip()
                before_topic_cnt = len(discovered)
                print(f"   🔎 {tab_label}ランダム項目 [{idx_u}/{max_topics}] 「{cand_lbl[:30]}」の話題のポスト(Top)を取得中: {sub_url}")
                try:
                    page.goto(sub_url, timeout=35000, wait_until="domcontentloaded")
                    time.sleep(2.0)
                    sub_rendered_ok = self._wait_for_page_render_or_reload(
                        sub_url,
                        'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
                        page_label=f"{tab_label}:{cand_lbl[:20]}",
                        wait_sec=12.0,
                        max_reloads=1,
                        empty_text_markers=("検索結果はありません", "No results for"),
                        verify_url=True,
                    )
                    if not sub_rendered_ok or not self._is_expected_page_url(page.url, sub_url):
                        print(f"   ⚠️ [誤抽出防止] {tab_label}項目「{cand_lbl[:20]}」への遷移/描画が確認できないためスキップします (現在URL: {page.url})")
                        continue
                    self._ensure_top_tab_on_search(page, sub_url)
                    eff_scroll_limit = max(1, int(scroll_limit or 15))
                    no_new_sub = 0
                    for sub_scroll in range(eff_scroll_limit):
                        if not self._is_expected_page_url(page.url, sub_url):
                            break
                        dom_before = len(seen_dom)
                        prev_db_skip = skip_stats.get("db_skipped", 0)
                        self._extract_tweets_from_current_timeline(page, seen, system_names, discovered, max_targets, should_skip_fn=should_skip_fn, seen_dom=seen_dom, skip_stats=skip_stats, pre_filter_fn=pre_filter_fn)
                        scroll_db_skip = skip_stats.get("db_skipped", 0) - prev_db_skip
                        db_note = f" (DB登録済・不可 {scroll_db_skip}件スキップ)" if scroll_db_skip > 0 else ""
                        print(f"   {tab_label}項目「{cand_lbl[:20]}」[{sub_scroll + 1}/{eff_scroll_limit}]: 新規 {len(discovered)}/{max_targets if max_targets > 0 else '無制限'}件{db_note}")
                        if max_targets > 0 and len(discovered) >= max_targets:
                            break
                        if len(seen_dom) == dom_before:
                            no_new_sub += 1
                            if no_new_sub >= 3:
                                print(f"   ℹ️ 「{cand_lbl[:20]}」でこれ以上新しいポストが読み込まれないため切り上げます。")
                                break
                        else:
                            no_new_sub = 0
                        self._scroll_timeline_and_wait(page, lag_retry=(len(seen_dom) == dom_before))
                except Exception as se:
                    print(f"   ⚠️ {tab_label}項目取得通知: {se}")

                if out_used_topics is not None and cand_lbl and len(discovered) > before_topic_cnt:
                    lbl_clean = str(cand_lbl).strip()
                    if lbl_clean and lbl_clean not in out_used_topics:
                        out_used_topics.append(lbl_clean)

                if max_targets > 0:
                    if len(discovered) >= max_targets:
                        print(f"   ✅ [{tab_label}] 目標人数 ({len(discovered)}/{max_targets}件) を取得したため探索を終了します。")
                        break
                    elif idx_u < max_topics:
                        print(f"   ℹ️ [{tab_label}] 「{cand_lbl[:30]}」終了時点で {len(discovered)}/{max_targets}件 のため、別ワードへ移動して目標人数まで取得を続けます...")
                else:
                    if len(discovered) > 0:
                        print(f"   ✅ [{tab_label}] 「{cand_lbl[:30]}」から {len(discovered)}件 取得したため探索を終了します。")
                        break
                    elif idx_u < max_topics:
                        print(f"   ℹ️ [{tab_label}] 「{cand_lbl[:30]}」は新規0件だったため、別ワードへフォールバックします...")

            if out_used_topics is not None and not out_used_topics and first_accessed_lbl:
                out_used_topics.append(first_accessed_lbl)

        # もしワード候補が見つからない／0件だった場合のみ探索画面を再読み込みしてフォールバック収集
        if not discovered:
            fb_ok = False
            try:
                page.goto(explore_url, timeout=35000, wait_until="domcontentloaded")
                time.sleep(2.0)
                fb_ok = self._wait_for_page_render_or_reload(
                    explore_url,
                    'div[data-testid="primaryColumn"] article[data-testid="tweet"]',
                    page_label=f"{tab_label}(再試行)",
                    wait_sec=10.0,
                    max_reloads=1,
                    tab_click_texts=target_tab_texts,
                    verify_url=True,
                )
            except Exception:
                fb_ok = False
            if fb_ok and self._is_expected_page_url(page.url, explore_url):
                fb_scrolls = max(1, min(8, int(scroll_limit or 5)))
                for scroll_idx in range(fb_scrolls):
                    if not self._is_expected_page_url(page.url, explore_url):
                        break
                    dom_before = len(seen_dom)
                    self._extract_tweets_from_current_timeline(page, seen, system_names, discovered, max_targets, should_skip_fn=should_skip_fn, seen_dom=seen_dom, skip_stats=skip_stats, pre_filter_fn=pre_filter_fn)
                    if max_targets > 0 and len(discovered) >= max_targets:
                        break
                    if page.locator('div[data-testid="primaryColumn"] article[data-testid="tweet"]').count() == 0 and scroll_idx == 0:
                        break
                    self._scroll_timeline_and_wait(page, lag_retry=(len(seen_dom) == dom_before))

        print(f"   📰 {tab_label}収集完了: 完全新規 {len(discovered)} 件抽出 (DB登録済・不可 {skip_stats['db_skipped']}件スキップ)")
        return discovered[:max_targets] if max_targets > 0 else discovered

    def collect_incoming_dms(
        self,
        own_account_id: str = "",
        max_convos: int = 10,
        passcode: str = "",
        stop_checker=None,
    ) -> list[dict]:
        """受信トレイ (https://x.com/messages) から相手から届いた未返信DM会話を収集"""
        import hashlib
        import urllib.parse

        page = self.ensure_page()
        self.activate_window()
        clean_own = normalize_screen_name(own_account_id or self.current_account_id or "").lower()
        eff_pass = passcode or self.current_passcode
        limit_cnt = max(1, int(max_convos or 10))
        results: list[dict] = []
        seen_convo_urls: set[str] = set()

        print("📥 [受信DM確認] https://x.com/messages を開いて未返信の受信DMを確認中...", flush=True)
        try:
            page.goto("https://x.com/messages", timeout=35000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ [受信DM確認] ページ遷移エラー: {ge}", flush=True)
            return results
        time.sleep(2.2)

        if self.is_passcode_prompt_active():
            unlocked = self.handle_passcode_prompt(
                passcode=eff_pass,
                account_id=clean_own,
                context_label="受信DM確認ロック解除",
            )
            if not unlocked:
                print("   🚫 [受信DM確認] 暗号化DMパスコード未解除のため、受信DM自動返信をスキップします。", flush=True)
                return results
            time.sleep(2.0)
            if "/chat/pin" in (page.url or "") or "/pin/recovery" in (page.url or ""):
                try:
                    page.goto("https://x.com/messages", timeout=30000, wait_until="domcontentloaded")
                    time.sleep(2.0)
                except Exception:
                    pass

        # 会話一覧の描画待機（最大12秒）
        row_selector = 'div[data-testid="conversation"], a[href*="/messages/"], a[href*="/i/chat/"]'
        wait_start = time.time()
        while time.time() - wait_start < 12.0:
            if stop_checker:
                stop_checker()
            if self.is_passcode_prompt_active():
                if self.handle_passcode_prompt(passcode=eff_pass, account_id=clean_own, context_label="受信DM一覧ロック解除"):
                    time.sleep(1.5)
                    continue
                return results
            try:
                if page.locator(row_selector).count() > 0:
                    break
            except Exception:
                pass
            time.sleep(0.5)

        def _collect_row_candidates() -> list:
            cands = []
            for sel in ('div[data-testid="conversation"]', 'a[href*="/messages/"]', 'a[href*="/i/chat/"]'):
                try:
                    locs = page.locator(sel).all()
                    for el in locs:
                        try:
                            if not el.is_visible():
                                continue
                            href = str(el.get_attribute("href") or "").strip().lower()
                            if href and any(ex in href for ex in ("/messages/compose", "/messages/settings", "/chat/pin", "/pin/recovery")):
                                continue
                            cands.append(el)
                        except Exception:
                            continue
                    if cands:
                        break
                except Exception:
                    continue
            return cands

        row_cands = _collect_row_candidates()
        if not row_cands:
            print("   ℹ️ [受信DM確認] 会話スレッドが見つかりませんでした。", flush=True)
            return results

        scan_limit = min(len(row_cands), limit_cnt * 2)
        for r_idx in range(scan_limit):
            if stop_checker:
                stop_checker()
            if len(results) >= limit_cnt:
                break

            # DOM再描画に備えて毎回再取得
            cur_rows = _collect_row_candidates()
            if r_idx >= len(cur_rows):
                break
            row_el = cur_rows[r_idx]
            try:
                row_preview = (row_el.inner_text() or "").strip()
            except Exception:
                row_preview = ""
            if any(skip_kw in row_preview for skip_kw in ("メッセージリクエスト", "Message requests")) and "/requests" in str(row_el.get_attribute("href") or "").lower():
                continue

            try:
                row_el.scroll_into_view_if_needed(timeout=3000)
                time.sleep(0.25)
                row_el.click(timeout=5000)
            except Exception:
                continue

            time.sleep(random.uniform(1.5, 2.2))

            if self.is_passcode_prompt_active():
                unlocked_c = self.handle_passcode_prompt(
                    passcode=eff_pass,
                    account_id=clean_own,
                    context_label="受信DM会話ロック解除",
                )
                if not unlocked_c:
                    try:
                        page.goto("https://x.com/messages", timeout=25000, wait_until="domcontentloaded")
                        time.sleep(1.5)
                    except Exception:
                        pass
                    continue
                time.sleep(1.8)

            cur_url = str(page.url or "").split("?")[0].split("#")[0].strip()
            cur_u_low = cur_url.lower()
            if ("/messages/" not in cur_u_low and "/i/chat/" not in cur_u_low) or any(
                ex in cur_u_low for ex in ("/messages/compose", "/messages/settings", "/messages/requests", "/chat/pin")
            ):
                continue
            if cur_u_low in seen_convo_urls:
                continue
            seen_convo_urls.add(cur_u_low)

            # 右ペイン / 会話画面内の状態・相手情報・最終メッセージ判定
            try:
                inspected = page.evaluate(
                    """(ownHandle) => {
                        const bodyTxt = ((document.body && (document.body.innerText || document.body.textContent)) || '').replace(/\\s+/g, '');
                        const readOnly = bodyTxt.includes('受信トレイは閉じられて') ||
                            bodyTxt.includes('受信トレイが閉じられて') ||
                            bodyTxt.includes('読み取り専用モードです') ||
                            bodyTxt.includes('You can no longer send Direct Messages');
                        if (readOnly) return { skipReason: 'read_only' };

                        const sysNames = new Set(['home','explore','notifications','messages','bookmarks','lists','profile','more','settings','compose','i','search','tos','privacy','help','login','signup','chat']);
                        let partnerHandle = '';
                        let partnerDisp = '';
                        const paneRoots = Array.from(document.querySelectorAll('section[role="region"], div[data-testid="DmScrollerContainer"], main[role="main"]'));
                        const headerZone = document.querySelector('div[data-testid="DmActivityViewport"], header, section[aria-label*="メッセージ"], section[aria-label*="Conversation"]') || document;
                        const links = headerZone.querySelectorAll('a[href^="/"]');
                        for (const a of links) {
                            const r = a.getBoundingClientRect();
                            if (!r || r.width === 0 || r.height === 0) continue;
                            if (window.innerWidth >= 700 && r.left < window.innerWidth * 0.28) continue;
                            const href = (a.getAttribute('href') || '').trim();
                            if (!href.startsWith('/') || href.startsWith('/i/') || href.includes('/messages') || href.includes('/status/')) continue;
                            const cand = href.replace(/^\\/+/, '').split('/')[0].split('?')[0].replace(/^@/, '');
                            if (!cand || sysNames.has(cand.toLowerCase())) continue;
                            if (ownHandle && cand.toLowerCase() === ownHandle.toLowerCase()) continue;
                            partnerHandle = cand;
                            const txt = (a.innerText || '').trim().split('\\n').map(s => s.trim()).filter(Boolean);
                            for (const ln of txt) {
                                if (!ln.startsWith('@')) { partnerDisp = ln; break; }
                            }
                            break;
                        }

                        // メッセージバブル取得 ([data-testid="messageEntry"] を最優先、なければ会話スクロール領域から推定)
                        let scroller = document.querySelector('div[data-testid="DmScrollerContainer"], div[data-testid="DmActivityViewport"]');
                        let entries = Array.from(document.querySelectorAll('[data-testid="messageEntry"]'));
                        if (!entries.length && scroller) {
                            entries = Array.from(scroller.querySelectorAll('div[dir="auto"], span[dir="auto"]'))
                                .map(el => el.closest('div[tabindex], div[role="listitem"], div') || el)
                                .filter(el => {
                                    const t = (el.innerText || '').trim();
                                    return t.length > 0 && t.length < 1500;
                                });
                        }

                        // 会話ペイン横幅基準の算出
                        let paneLeft = window.innerWidth >= 700 ? window.innerWidth * 0.35 : 0;
                        let paneRight = window.innerWidth;
                        if (scroller) {
                            const sr = scroller.getBoundingClientRect();
                            if (sr && sr.width > 180) {
                                paneLeft = sr.left;
                                paneRight = sr.right;
                            }
                        }
                        const paneMid = (paneLeft + paneRight) / 2;

                        const parsedMsgs = [];
                        const seenTexts = new Set();
                        for (const el of entries) {
                            const r = el.getBoundingClientRect();
                            if (!r || r.width < 12 || r.height < 10) continue;
                            if (r.left < paneLeft - 40) continue;
                            const rawT = (el.innerText || '').trim();
                            if (!rawT) continue;
                            const lines = rawT.split('\\n').map(s => s.trim()).filter(Boolean);
                            const cleanLines = lines.filter(ln => !/^(既読|送信済み|Seen|Sent|午前|午後|\\d{1,2}:\\d{2}|\\d{4}年)/.test(ln));
                            const msgTxt = cleanLines.join('\\n').trim() || rawT;
                            if (!msgTxt) continue;
                            if (/^(メッセージリクエスト|暗号化されたメッセージ|このチャットはエンドツーエンド)/.test(msgTxt)) continue;

                            const bubble = el.querySelector('div[dir="auto"], div[style*="background"], [data-testid="messageEntry"] > div') || el;
                            const br = bubble.getBoundingClientRect ? bubble.getBoundingClientRect() : r;
                            const distLeft = Math.abs(br.left - paneLeft);
                            const distRight = Math.abs(paneRight - br.right);
                            const midX = (br.left + br.right) / 2;
                            // 右寄せバブルまたは「送信済み/既読」を含む場合は自分の送信とみなす
                            const hasSentMark = /(既読|送信済み|Seen|Sent)/.test(rawT) && br.left > paneLeft + 40;
                            const isOutgoing = hasSentMark || (distRight + 24 < distLeft) || (midX > paneMid + 35);
                            const key = `${Math.round(br.top)}:${msgTxt.slice(0, 60)}`;
                            if (seenTexts.has(key)) continue;
                            seenTexts.add(key);
                            parsedMsgs.push({
                                text: msgTxt,
                                outgoing: isOutgoing,
                                top: br.top
                            });
                        }

                        parsedMsgs.sort((a, b) => a.top - b.top);
                        if (!parsedMsgs.length) {
                            return { skipReason: 'no_messages', partnerHandle, partnerDisp };
                        }
                        const lastMsg = parsedMsgs[parsedMsgs.length - 1];
                        if (lastMsg.outgoing) {
                            return { skipReason: 'already_replied', partnerHandle, partnerDisp };
                        }
                        const recentSlice = parsedMsgs.slice(-5).map(m => `${m.outgoing ? '[自分]' : '[相手]'} ${m.text}`);
                        return {
                            skipReason: '',
                            partnerHandle,
                            partnerDisp,
                            lastIncomingText: lastMsg.text,
                            threadContext: recentSlice.join('\\n')
                        };
                    }""",
                    clean_own,
                )
            except Exception:
                inspected = None

            if not isinstance(inspected, dict) or inspected.get("skipReason"):
                continue

            last_txt = str(inspected.get("lastIncomingText") or "").strip()
            if not last_txt:
                continue

            p_handle = normalize_screen_name(str(inspected.get("partnerHandle") or ""))
            p_disp = str(inspected.get("partnerDisp") or "").strip()
            if not p_handle and row_preview:
                for tok in row_preview.split():
                    if tok.startswith("@") and len(tok) > 1:
                        cand_h = normalize_screen_name(tok)
                        if cand_h and cand_h.lower() != clean_own:
                            p_handle = cand_h
                            break
            if p_handle and clean_own and p_handle.lower() == clean_own:
                continue

            key_src = f"{cur_u_low}|{last_txt[:220]}"
            convo_key = hashlib.sha1(key_src.encode("utf-8", errors="ignore")).hexdigest()[:24]
            results.append({
                "convo_key": convo_key,
                "convo_url": cur_url,
                "screen_name": p_handle or "unknown_dm_user",
                "display_name": p_disp,
                "last_incoming_text": last_txt,
                "thread_context": str(inspected.get("threadContext") or last_txt),
            })

            # 次のリストアイテムに戻りやすいよう一覧が必要な場合は /messages へ戻す（通常スプリット時はそのまま維持）
            try:
                if page.locator('div[data-testid="conversation"]').count() == 0:
                    page.goto("https://x.com/messages", timeout=25000, wait_until="domcontentloaded")
                    time.sleep(1.5)
            except Exception:
                pass

        print(f"   📥 [受信DM確認] 未返信候補を {len(results)}件 抽出しました。", flush=True)
        return results

    def send_dm_in_conversation(
        self,
        convo_url: str,
        message_text: str,
        passcode: str = "",
        target_display_name: str = "",
        partner_screen_name: str = "",
        incoming_text: str = "",
    ) -> tuple[str, str]:
        """既存のDM会話URLを開き、自然な閲覧待機後に返信DMを送信する"""
        page = self.ensure_page()
        self.activate_window(force=True)
        eff_pass = passcode or self.current_passcode
        clean_partner = normalize_screen_name(partner_screen_name or "")

        try:
            page.goto(convo_url, timeout=35000, wait_until="domcontentloaded")
        except Exception as ge:
            return "FAILED", f"会話URL遷移エラー: {ge}"
        time.sleep(1.8)

        if self.is_passcode_prompt_active():
            unlocked = self.handle_passcode_prompt(
                passcode=eff_pass,
                account_id=self.current_account_id or clean_partner,
                context_label="受信DM返信ロック解除",
            )
            if not unlocked:
                return "DM_REJECTED", "暗号化パスコード未解除"
            time.sleep(2.0)
            if "/chat/pin" in (page.url or "") or "/pin/recovery" in (page.url or ""):
                try:
                    page.goto(convo_url, timeout=30000, wait_until="domcontentloaded")
                    time.sleep(2.0)
                except Exception:
                    pass

        # 自然な読む時間（相手メッセージ文字数に応じて2〜6秒）
        read_sec = min(6.0, max(1.8, self.compute_human_reading_seconds(len(incoming_text or ""), context_kind="dm") * 0.5))
        time.sleep(read_sec)

        composer_selectors = [
            'div[data-testid="dmComposerTextInput"]',
            'div[data-testid="dmComposerTextInput"] [contenteditable="true"]',
            'aside[aria-label*="メッセージ"] [contenteditable="true"]',
            'aside[aria-label*="メッセージ"] textarea',
            'div[role="textbox"]:not([data-testid*="Search"]):not([aria-label*="検索"]):not([placeholder*="検索"])',
            'textarea:not([data-testid*="Search"]):not([aria-label*="検索"]):not([placeholder*="検索"])',
            '[contenteditable="true"]:not([data-testid*="Search"]):not([aria-label*="検索"])',
        ]
        composer = None
        wait_deadline = time.time() + 18.0
        while time.time() < wait_deadline:
            try:
                body_c = (page.locator("body").inner_text() or "").replace(" ", "").replace("\n", "")
                if any(kw in body_c for kw in ("受信トレイは閉じられて", "読み取り専用モードです", "Youcannolongersend")):
                    return "INBOX_CLOSED", "会話が読み取り専用/受信トレイ閉鎖"
            except Exception:
                pass
            for sel in composer_selectors:
                try:
                    loc = page.locator(sel)
                    for idx in range(min(loc.count(), 4)):
                        cand = loc.nth(idx)
                        if cand.is_visible():
                            resolved = self._resolve_editable_locator(page, cand)
                            if resolved is not None and resolved.is_visible():
                                composer = resolved
                                break
                            composer = cand
                            break
                    if composer is not None:
                        break
                except Exception:
                    pass
            if composer is not None:
                break
            time.sleep(0.5)

        if composer is None:
            return "DM_REJECTED", "DM返信入力欄が見つかりません"

        try:
            c_box = composer.bounding_box(timeout=3500)
            if c_box:
                cx = c_box["x"] + max(18.0, min(c_box["width"] * 0.5, c_box["width"] - 18.0))
                cy = c_box["y"] + c_box["height"] / 2.0
                self.bezier_mouse_move(cx, cy)
                page.mouse.click(cx, cy)
            else:
                composer.click(timeout=3500)
            time.sleep(0.35)
        except Exception as ce:
            return "DM_REJECTED", f"DM返信入力欄フォーカス失敗: {ce}"

        final_text = format_template_message(
            message_text,
            target_display_name or clean_partner,
            clean_partner,
            preserve_unresolved=False,
        )
        typed_ok = self.human_type(composer, final_text, verify_focus=True)
        if not typed_ok:
            return "DM_REJECTED", "DM返信入力中にフォーカス喪失"
        time.sleep(random.uniform(0.9, 1.6))

        sent = False
        send_loc = page.locator('[data-testid="dmComposerSendButton"], button[aria-label*="送信"], [role="button"][aria-label*="送信"], [aria-label="Send message"], [aria-label="Send"], button:has-text("送信")')
        for si in range(min(send_loc.count(), 5)):
            sb = send_loc.nth(si)
            try:
                if sb.is_visible() and sb.is_enabled() and sb.get_attribute("aria-disabled") != "true":
                    sb_box = sb.bounding_box()
                    if sb_box:
                        self.bezier_mouse_move(sb_box["x"] + sb_box["width"] / 2, sb_box["y"] + sb_box["height"] / 2)
                        time.sleep(random.uniform(0.25, 0.5))
                        page.mouse.click(sb_box["x"] + sb_box["width"] / 2, sb_box["y"] + sb_box["height"] / 2)
                    else:
                        sb.click()
                    time.sleep(random.uniform(1.8, 3.0))
                    sent = True
                    break
            except Exception:
                pass
        if not sent:
            page.keyboard.press("Enter")
            time.sleep(2.0)

        rl_warn = self.detect_rate_limit_warning(page)
        if rl_warn:
            return "RATE_LIMITED", rl_warn
        return "SUCCESS", "受信DM返信送信完了"

    def collect_incoming_replies(
        self,
        own_account_id: str,
        max_items: int = 10,
        stop_checker=None,
    ) -> list[dict]:
        """通知のメンション/リプライ (https://x.com/notifications/mentions) から自分宛のリプライを収集"""
        page = self.ensure_page()
        self.activate_window()
        clean_own = normalize_screen_name(own_account_id or self.current_account_id or "").lower()
        limit_cnt = max(1, int(max_items or 10))
        results: list[dict] = []
        seen_urls: set[str] = set()
        system_names = {
            "home", "explore", "notifications", "messages", "bookmarks", "lists",
            "profile", "more", "settings", "compose", "i", "search", "tos",
            "privacy", "help", "login", "signup", "hashtag",
        }

        print("📥 [受信リプ確認] https://x.com/notifications/mentions を開いて自分宛リプライを確認中...", flush=True)
        try:
            page.goto("https://x.com/notifications/mentions", timeout=35000, wait_until="domcontentloaded")
        except Exception as ge:
            print(f"   ⚠️ [受信リプ確認] ページ遷移エラー: {ge}", flush=True)
            return results

        rendered_ok = self._wait_for_page_render_or_reload(
            "https://x.com/notifications/mentions",
            'article[data-testid="tweet"]',
            page_label="受信リプ通知",
            wait_sec=12.0,
            max_reloads=1,
            verify_url=False,
        )
        if not rendered_ok:
            print("   ℹ️ [受信リプ確認] 自分宛リプライはまだ見つかりませんでした。", flush=True)
            return results

        for scroll_idx in range(5):
            if stop_checker:
                stop_checker()
            articles = page.locator('article[data-testid="tweet"]').all()
            for tweet in articles:
                try:
                    t_info = self._inspect_tweet_article(tweet)
                    if t_info.get("is_ad") or t_info.get("is_repost"):
                        continue

                    links = []
                    user_box = tweet.locator('div[data-testid="User-Name"]')
                    if user_box.count() > 0:
                        links = user_box.locator('a[role="link"]').all()
                    if not links:
                        links = tweet.locator('a[role="link"][href^="/"]').all()

                    clean_u = ""
                    for link in links:
                        href = str(link.get_attribute("href") or "")
                        if href.startswith("/") and not href.startswith("/i/") and "/status/" not in href and "/search" not in href:
                            cand_u = normalize_screen_name(href.strip("/").split("/")[0].split("?")[0])
                            if cand_u and cand_u.lower() not in system_names:
                                clean_u = cand_u
                                break
                    if not clean_u or (clean_own and clean_u.lower() == clean_own):
                        continue

                    tweet_url = ""
                    try:
                        time_els = tweet.locator("time")
                        if time_els.count() > 0:
                            parent_a = time_els.first.locator('xpath=ancestor::a[contains(@href, "/status/")]')
                            if parent_a.count() > 0:
                                th = str(parent_a.first.get_attribute("href") or "").split("?")[0].split("#")[0]
                                if "/status/" in th:
                                    tweet_url = f"https://x.com{th}" if th.startswith("/") else th
                        if not tweet_url:
                            for sl in tweet.locator('a[href*="/status/"]').all():
                                sh = str(sl.get_attribute("href") or "").split("?")[0].split("#")[0]
                                if "/status/" in sh and not any(ex in sh for ex in ("/analytics", "/photo/", "/video/")):
                                    tweet_url = f"https://x.com{sh}" if sh.startswith("/") else sh
                                    break
                    except Exception:
                        pass

                    if not tweet_url or "/status/" not in tweet_url:
                        continue
                    url_key = tweet_url.lower()
                    if url_key in seen_urls:
                        continue
                    seen_urls.add(url_key)

                    tweet_id = tweet_url.rstrip("/").split("/status/")[-1].split("/")[0].split("?")[0]
                    disp_name = ""
                    if user_box.count() > 0:
                        try:
                            for ln in [l.strip() for l in (user_box.first.inner_text() or "").splitlines() if l.strip()]:
                                if ln.startswith("@") or ln.startswith("·") or ln.startswith("・") or ln in ("認証済みアカウント", "Verified account", "Verified"):
                                    continue
                                disp_name = ln
                                break
                        except Exception:
                            pass

                    tweet_text = str(t_info.get("tweet_text") or "").strip()
                    if not tweet_text:
                        try:
                            tt_el = tweet.locator('div[data-testid="tweetText"]')
                            if tt_el.count() > 0:
                                tweet_text = (tt_el.first.inner_text() or "").strip()
                        except Exception:
                            pass

                    results.append({
                        "tweet_id": tweet_id or tweet_url,
                        "tweet_url": tweet_url,
                        "screen_name": clean_u,
                        "display_name": disp_name,
                        "tweet_text": tweet_text,
                        "parent_tweet_text": "",
                        "media_info": str(t_info.get("media_summary") or ""),
                        "quoted_text": str(t_info.get("quoted_text") or ""),
                    })
                    if len(results) >= limit_cnt * 2:
                        break
                except Exception:
                    continue

            if len(results) >= limit_cnt * 2 or scroll_idx >= 4:
                break
            self._scroll_timeline_and_wait(page, lag_retry=False)

        print(f"   📥 [受信リプ確認] 自分宛リプライ候補を {len(results)}件 抽出しました。", flush=True)
        return results

    def close(self):
        """ブラウザの安全な終了（Cookie・localStorage・IndexedDB暗号化鍵の安全保存と完全ディスクフラッシュ）"""
        self._closing = True
        try:
            self.save_portable_session(clear_rebind_flag=False)
            for hp in list(getattr(self, "_helper_pages", set()) or ()):
                try:
                    hp.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
                try:
                    if not hp.is_closed():
                        hp.close()
                except Exception:
                    pass
            try:
                if self._helper_pages:
                    self._helper_pages.clear()
            except Exception:
                pass
            if self.page and not self.page.is_closed():
                try:
                    self.page.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
                try:
                    self.page.wait_for_timeout(150)
                except Exception:
                    pass
            if self.context:
                try:
                    self.context.unroute_all(behavior="ignoreErrors")
                except Exception:
                    pass
                try:
                    for cp in list(self.context.pages or ()):
                        try:
                            cp.unroute_all(behavior="ignoreErrors")
                        except Exception:
                            pass
                except Exception:
                    pass
                try:
                    time.sleep(0.15)
                except Exception:
                    pass
                try:
                    self.context.close()
                except Exception:
                    pass
            if self.browser:
                try:
                    self.browser.close()
                except Exception:
                    pass
            if self.playwright:
                try:
                    self.playwright.stop()
                except Exception:
                    pass
        except Exception:
            pass
        finally:
            self.page = None
            self.context = None
            self.browser = None
            self.playwright = None
            time.sleep(0.5)
            if self.user_data_dir:
                try:
                    release_profile_session_lock(self.user_data_dir)
                except Exception:
                    pass
                if self.auto_cache_cleanup:
                    try:
                        cleanup_profile_cache(self.user_data_dir)
                    except Exception:
                        pass
                try:
                    sanitize_chrome_profile_exit_state(self.user_data_dir)
                except Exception:
                    pass

    def restart_browser(self):
        """ブラウザウィンドウを一度安全に閉じて、再起動（Cookie/ログインセッション完全維持）"""
        print("🚪 ブラウザウィンドウを一度終了し、再起動します...")
        try:
            self.close()
        except Exception as e:
            print(f"   (ブラウザ終了通知: {e})")
        time.sleep(1.5)
        self.start(self.user_data_dir)
        print("   ✅ ブラウザウィンドウを再起動しました（ログイン状態維持）")
        return self.ensure_page()

    def check_error_screen(self, page: Page = None) -> bool:
        """Xの『問題が発生しました』エラー画面を厳格に判定（通常ローディングのくるくるやツイート本文との誤検知を完全防止）"""
        try:
            p = page or self.ensure_page()
            if p is None or p.is_closed():
                return False

            # 実コンテンツ（ツイート・トレンド・ユーザー一覧・プロフィール名）が既に描画されている場合はエラー画面ではない
            try:
                if p.locator('article[data-testid="tweet"], div[data-testid="trend"], [data-testid="UserCell"], div[data-testid="UserName"]').count() > 0:
                    return False
            except Exception:
                pass

            # Xの真のエラー画面（empty_state または error-detail）
            empty_btn = p.locator('button[data-testid="empty_state_button_text"]')
            if empty_btn.count() > 0 and empty_btn.first.is_visible():
                return True

            err_detail = p.locator('div[data-testid="error-detail"]')
            if err_detail.count() > 0 and err_detail.first.is_visible():
                return True

            retry_btn = p.locator('button:has-text("やりなおす"), button:has-text("再読み込み")')
            if retry_btn.count() > 0 and retry_btn.first.is_visible():
                return True
        except Exception:
            pass
        return False

    def recover_if_stuck(self, current_url: str = "", reason: str = "") -> bool:
        """
        エラー画面や読み込み遅延を検知した場合に、ブラウザウィンドウを閉じずに
        ページ内での「やりなおす」クリックまたはページ再読み込み (page.reload) で安全に復帰する
        """
        print(f"🔄 [リカバリ] Xの読み込み遅延/エラー画面を検知 (理由: {reason or '読み込み遅延'})。ページ内再試行を実行します...")
        page = self.ensure_page()
        if page is None or page.is_closed():
            return False

        # 1. まず「やりなおす」ボタンがあればクリック
        try:
            retry_btn = page.locator('button[data-testid="empty_state_button_text"], button:has-text("やりなおす"), button:has-text("再読み込み"), button:has-text("再試行"), button:has-text("Retry")')
            if retry_btn.count() > 0 and retry_btn.first.is_visible():
                print("   👉 「やりなおす」ボタンをクリックして再描画を試行します...")
                retry_btn.first.click()
                time.sleep(3.0)
                if not self.check_error_screen(page):
                    print("   ✨ 「やりなおす」クリックでページが正常回復しました！")
                    return True
        except Exception:
            pass

        # 2. 「やりなおす」ボタンがない、または回復しない場合はブラウザウィンドウを維持したままページ内再読み込み (F5)
        print("   🔄 ウィンドウは維持したまま、ページ内再読み込み (リロード) を実行します...")
        try:
            if current_url and "x.com" in current_url:
                page.goto(current_url, timeout=30000, wait_until="domcontentloaded")
            else:
                page.reload(timeout=30000, wait_until="domcontentloaded")
            time.sleep(3.0)
            print("   ✅ ページの再読み込みを完了しました")
            return True
        except Exception as e:
            print(f"   ⚠️ ページ再読み込み通知: {e}")
            return False

