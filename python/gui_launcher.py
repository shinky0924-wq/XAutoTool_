"""
X(Twitter) 自動DMツール Pro - 統合単一ウィンドウ GUIアプリ (gui_launcher.py / gui_launcher.pyw)
・黒いコマンドプロンプト画面不要の1画面完結型
・「アカウント情報.xlsx」「アカウント名.xlsx」「アカウント名.db」を起動時に自動全読み込み
・各モード (検索最新/おすすめ/リプライURL/フォローURL) と実行設定をビジュアル表示
・初回セットアップ・単体テスト・本番実行・送信履歴管理まで全て1つのウィンドウで操作可能
"""

import os
import sys
import re
import time
import io
import traceback
import subprocess
import threading
import sqlite3
import multiprocessing

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR and SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)


def _resolve_base_dir() -> str:
    if getattr(sys, 'frozen', False):
        return os.path.dirname(os.path.abspath(sys.executable))
    env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
    if env_dir and os.path.isdir(env_dir):
        return os.path.normpath(env_dir)
    if os.path.basename(SCRIPT_DIR) in ("_app", "python"):
        return os.path.dirname(SCRIPT_DIR)
    return SCRIPT_DIR


BASE_DIR = _resolve_base_dir()
if BASE_DIR and BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)
try:
    os.chdir(BASE_DIR)
except Exception:
    pass


class _SafeNullStream(io.TextIOBase):
    """PyInstaller console=False 環境で sys.stdout/sys.stderr が None のときの AttributeError 防止"""
    def write(self, s):
        return len(s) if isinstance(s, str) else 0

    def flush(self):
        pass

    def isatty(self):
        return False


if sys.stdout is None:
    sys.stdout = _SafeNullStream()
if sys.stderr is None:
    sys.stderr = _SafeNullStream()

# Windows CP932 / Emoji UnicodeEncodeError 対策
if sys.platform == "win32":
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


def _early_log_dir(base_dir: str) -> str:
    for folder_name in ("logフォルダ", "log", "logs"):
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    p = os.path.join(base_dir, "logフォルダ")
    try:
        os.makedirs(p, exist_ok=True)
        return p
    except Exception:
        return base_dir


def _report_startup_crash(title: str, err: Exception):
    err_trace = traceback.format_exc()
    log_path = os.path.join(_early_log_dir(BASE_DIR), "launch_error.log")
    try:
        with open(log_path, "w", encoding="utf-8") as f:
            f.write(err_trace)
    except Exception:
        pass
    msg = (
        f"アプリケーション起動中にエラーが発生しました:\n\n{err}\n\n"
        f"詳細ログ: {log_path}\n"
        "※ tools フォルダ内の診断バッチでも原因を確認できます。"
    )
    shown = False
    try:
        messagebox.showerror(title, msg)
        shown = True
    except Exception:
        pass
    if not shown and sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, msg, title, 0x10)
        except Exception:
            pass


def ensure_gui_without_console(entry_script: str):
    """console付き python.exe で起動された場合、pythonw.exe へ自動切替して黒いCMD画面との2重起動を防ぐ"""
    if sys.platform != "win32" or getattr(sys, "frozen", False):
        return
    if any(a.startswith("--cli") or a in ("--no-relaunch", "--keep-console") for a in sys.argv[1:]):
        return
    exe_base = os.path.basename(sys.executable).lower()
    if "pythonw" in exe_base:
        return

    pyw_hits = []
    same_swap = re.sub(r'python(\d*(?:\.\d+)?)\.exe$', r'pythonw\1.exe', sys.executable, flags=re.IGNORECASE)
    if same_swap.lower() != sys.executable.lower() and os.path.lexists(same_swap):
        pyw_hits.append(same_swap)

    base_exe = getattr(sys, "_base_executable", "") or ""
    if base_exe:
        base_swap = re.sub(r'python(\d*(?:\.\d+)?)\.exe$', r'pythonw\1.exe', base_exe, flags=re.IGNORECASE)
        if base_swap.lower() != base_exe.lower() and os.path.lexists(base_swap) and base_swap not in pyw_hits:
            pyw_hits.append(base_swap)

    cand_dirs = [
        os.path.dirname(sys.executable),
        os.path.dirname(base_exe) if base_exe else "",
        sys.exec_prefix or "",
        getattr(sys, "base_exec_prefix", "") or "",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft", "WindowsApps"),
    ]
    cand_names = ["pythonw.exe", "pythonw3.12.exe", "pythonw3.13.exe", "pythonw3.11.exe", "pythonw3.10.exe", "pythonw3.14.exe"]
    for d in cand_dirs:
        if not d:
            continue
        for n in cand_names:
            p = os.path.join(d, n)
            if os.path.lexists(p) and p not in pyw_hits:
                pyw_hits.append(p)

    for pyw in pyw_hits:
        try:
            chk = subprocess.run(
                [pyw, "-c", "import sys, tkinter; sys.exit(0)"],
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000),
                timeout=5,
            )
            if chk.returncode != 0:
                continue
        except Exception:
            continue
        try:
            flags = getattr(subprocess, "DETACHED_PROCESS", 0x00000008) | getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0x00000200)
            env = os.environ.copy()
            env.setdefault("X_AUTO_DM_BASE_DIR", BASE_DIR)
            subprocess.Popen(
                [pyw, entry_script, "--no-relaunch"] + sys.argv[1:],
                cwd=BASE_DIR,
                env=env,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                close_fds=True,
                creationflags=flags,
            )
            os._exit(0)
        except Exception:
            pass

    try:
        import ctypes
        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 0)
        ctypes.windll.kernel32.FreeConsole()
    except Exception:
        pass


def _ensure_prelaunch_env():
    if getattr(sys, "frozen", False):
        return
    for folder_name in ("logフォルダ", "dbフォルダ", "スクショフォルダ", "browser_profiles"):
        try:
            os.makedirs(os.path.join(BASE_DIR, folder_name), exist_ok=True)
        except Exception:
            pass
    acc_info = os.path.join(BASE_DIR, "アカウント情報.xlsx")
    acc_name = os.path.join(BASE_DIR, "アカウント名.xlsx")
    if not os.path.exists(acc_info) and not os.path.exists(acc_name):
        msg = (
            "【警告】ZIPファイルが「すべて展開（解凍）」されていません！\n\n"
            "ダウンロードしたZIPファイルを右クリックし、\n"
            "「すべて展開」をクリックして展開されたフォルダ内で実行してください。"
        )
        try:
            import tkinter as _tk
            from tkinter import messagebox as _mb
            r = _tk.Tk()
            r.withdraw()
            _mb.showerror("ZIP未解凍エラー", msg)
            r.destroy()
        except Exception:
            pass
        sys.exit(1)
    missing = []
    for mod in ("openpyxl", "playwright"):
        try:
            __import__(mod)
        except ImportError:
            missing.append(mod)
    if missing:
        try:
            py_exe = sys.executable
            if sys.platform == "win32" and py_exe.lower().endswith("pythonw.exe"):
                cand = os.path.join(os.path.dirname(py_exe), "python.exe")
                if os.path.isfile(cand):
                    py_exe = cand
            req_path = os.path.join(SCRIPT_DIR, "requirements.txt")
            if not os.path.exists(req_path):
                req_path = os.path.join(BASE_DIR, "requirements.txt")
            flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000) if sys.platform == "win32" else 0
            if os.path.exists(req_path):
                subprocess.run([py_exe, "-m", "pip", "install", "-r", req_path], check=True, creationflags=flags)
            else:
                subprocess.run([py_exe, "-m", "pip", "install", "openpyxl", "playwright"], check=True, creationflags=flags)
            subprocess.run([py_exe, "-m", "playwright", "install", "--force", "chromium"], check=True, creationflags=flags)
        except Exception as e:
            try:
                import tkinter as _tk
                from tkinter import messagebox as _mb
                r = _tk.Tk()
                r.withdraw()
                _mb.showerror(
                    "ライブラリ自動セットアップ失敗",
                    f"必須ライブラリ ({', '.join(missing)}) の自動セットアップに失敗しました:\n\n{e}\n\n"
                    "インターネット接続を確認し、tools フォルダ内の「00_初回環境構築_必要な場合.bat」を実行してください。",
                )
                r.destroy()
            except Exception:
                pass
            sys.exit(1)


try:
    if __name__ == "__main__":
        _ensure_prelaunch_env()
    import tkinter as tk
    from tkinter import ttk, messagebox, scrolledtext, filedialog, simpledialog
    from config_manager import ConfigManager
except Exception as _boot_err:
    if __name__ == "__main__":
        _report_startup_crash("起動初期化エラー", _boot_err)
        sys.exit(1)
    raise

def normalize_screen_name(val: str) -> str:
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

def sanitize_filename(name: str) -> str:
    """Windowsのファイル名・フォルダ名として使えない禁止文字 (\ / : * ? " < > | @) を _ に安全変換"""
    if not name:
        return "default"
    s = str(name).strip().lstrip("@")
    return re.sub(r'[\\/*?:"<>|]', '_', s)

try:
    import openpyxl
except ImportError:
    openpyxl = None

def get_db_dir(base_dir: str) -> str:
    """dbフォルダ (またはdb) のパスを取得し、無ければ自動作成"""
    for folder_name in ["dbフォルダ", "db", "dbs"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    p = os.path.join(base_dir, "dbフォルダ")
    os.makedirs(p, exist_ok=True)
    return p

def get_log_dir(base_dir: str) -> str:
    """logフォルダ (またはlog) のパスを取得し、無ければ自動作成"""
    for folder_name in ["logフォルダ", "log", "logs"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    p = os.path.join(base_dir, "logフォルダ")
    os.makedirs(p, exist_ok=True)
    return p

def get_screenshot_dir(base_dir: str) -> str:
    """スクショフォルダのパスを取得し、無ければ自動作成"""
    for folder_name in ["スクショフォルダ", "screenshots", "screenshot", "error_screenshots"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    p = os.path.join(base_dir, "スクショフォルダ")
    os.makedirs(p, exist_ok=True)
    return p

def get_account_db_path(base_dir: str, account_name: str) -> str:
    """アカウント名に応じた個別DBパス (dbフォルダ/アカウント名.DB) を取得"""
    db_dir = get_db_dir(base_dir)
    clean = normalize_screen_name(account_name) or str(account_name).strip()
    p_upper = os.path.join(db_dir, f"{clean}.DB")
    p_lower = os.path.join(db_dir, f"{clean}.db")
    return p_lower if os.path.exists(p_lower) else p_upper

def get_account_log_path(base_dir: str, account_name: str) -> str:
    """アカウント名に応じた個別ログファイルパス (logフォルダ/アカウント名.log) を取得"""
    log_dir = get_log_dir(base_dir)
    clean = normalize_screen_name(account_name) or str(account_name).strip()
    return os.path.join(log_dir, f"{clean}.log")

try:
    from db_manager import (
        DatabaseManager,
        AccountHealthManager,
        load_launcher_prefs,
        save_launcher_prefs,
        read_watchdog_heartbeat,
        mark_runtime_clean_stop,
        load_runtime_recovery_state,
        reset_wait_times_state,
        get_wait_status_summary,
    )
except Exception:
    DatabaseManager = None
    AccountHealthManager = None
    load_launcher_prefs = None
    save_launcher_prefs = None
    read_watchdog_heartbeat = None
    mark_runtime_clean_stop = None
    load_runtime_recovery_state = None
    reset_wait_times_state = None
    get_wait_status_summary = None

try:
    from config_manager import (
        is_within_active_hours,
        export_account_package,
        inspect_account_package,
        import_account_package,
        has_profile_active_locks,
        normalize_target_filter_mode,
        parse_ng_words_list,
        _default_target_filter_settings,
    )
except Exception:
    def is_within_active_hours(_spec: str, _now=None):
        return True, 0
    export_account_package = None
    inspect_account_package = None
    import_account_package = None
    has_profile_active_locks = None
    def normalize_target_filter_mode(val: str) -> str:
        s = str(val or "").strip().lower()
        if "抽出" in s or s.startswith("2") or s == "extract_only":
            return "extract_only"
        if "判定" in s or s.startswith("1") or s == "filter_and_run":
            return "filter_and_run"
        return "off"
    def parse_ng_words_list(raw: str) -> list:
        return [w.strip() for w in re.split(r"[,、\r\n]+", str(raw or "")) if w.strip()]
    def _default_target_filter_settings() -> dict:
        return {
            "mode": "off",
            "target_condition": "",
            "exclude_condition": "",
            "ng_words": "",
            "fetch_profile_and_posts": True,
            "strict_no_fallback": True,
        }

class AppLauncherGUI:
    def get_db_dir(self) -> str:
        return get_db_dir(self.base_dir)

    def get_log_dir(self) -> str:
        return get_log_dir(self.base_dir)

    def get_screenshot_dir(self) -> str:
        return get_screenshot_dir(self.base_dir)

    def __init__(self, root):
        self.root = root
        self.root.title("X(Twitter) 自動DM・リプライ・送信ツール Pro 【統合コントロールセンター】")
        self.root.geometry("1020x750")
        self.root.minsize(920, 620)

        self.base_dir = BASE_DIR
        self.script_dir = SCRIPT_DIR
        self.running_process = None
        acc_path = os.path.join(self.base_dir, "アカウント情報.xlsx")
        name_path = os.path.join(self.base_dir, "アカウント名.xlsx")
        self.config_mgr = ConfigManager(acc_path, name_path, self.base_dir)

        # アプリ終了ハンドラー（ウィンドウの「×」で閉じたら裏の全プロセス・ブラウザを確実に全停止）
        self.root.protocol("WM_DELETE_WINDOW", self.on_window_close)

        # 設定キャッシュ
        self.accounts_data = []
        self.keywords_data = []
        self.reply_urls_data = []
        self.follow_urls_data = []
        self.dm_templates = []
        self.reply_templates = []
        self.quote_templates = []
        self.ai_prompt_config = {}

        # UI構築
        self._create_widgets()

        # 起動時にExcel設定・アカウント・ターゲット・DBを自動全読み込み
        self.reload_all_configs()

    def _create_widgets(self):
        # 1. 最上部ヘッダー
        header_frame = tk.Frame(self.root, bg="#0F172A", padx=16, pady=10)
        header_frame.pack(fill=tk.X)

        title_box = tk.Frame(header_frame, bg="#0F172A")
        title_box.pack(side=tk.LEFT)

        title_label = tk.Label(
            title_box,
            text="X(Twitter) 自動DM・リプライ送信ツール Pro",
            font=("Meiryo", 13, "bold"),
            fg="white",
            bg="#0F172A"
        )
        title_label.pack(anchor="w")

        sub_label = tk.Label(
            title_box,
            text="💡 1窓ローテーション巡回 (常に1画面のみ) | ⚡ 通信軽量化3段階 (2=安全軽量 / 1=全遮断 / 0=通常読込)",
            font=("Meiryo", 8),
            fg="#94A3B8",
            bg="#0F172A"
        )
        sub_label.pack(anchor="w")

        # ヘッダー右側: Excelファイル直接起動ボタン
        btn_bar = tk.Frame(header_frame, bg="#0F172A")
        btn_bar.pack(side=tk.RIGHT)

        btn_acc = tk.Button(btn_bar, text="📗 アカウント情報.xlsx", bg="#1E293B", fg="#38BDF8", font=("Meiryo", 8, "bold"), relief=tk.FLAT, padx=8, pady=4, cursor="hand2", command=lambda: self._open_file("アカウント情報.xlsx"))
        btn_acc.pack(side=tk.LEFT, padx=3)

        self.btn_name = tk.Button(btn_bar, text="📘 アカウント名.xlsx", bg="#1E293B", fg="#38BDF8", font=("Meiryo", 8, "bold"), relief=tk.FLAT, padx=8, pady=4, cursor="hand2", command=lambda: self._open_file(getattr(self, "current_target_file_name", "アカウント名.xlsx")))
        self.btn_name.pack(side=tk.LEFT, padx=3)

        btn_folder = tk.Button(btn_bar, text="📂 フォルダ", bg="#334155", fg="white", font=("Meiryo", 8), relief=tk.FLAT, padx=8, pady=4, cursor="hand2", command=lambda: os.startfile(self.base_dir))
        btn_folder.pack(side=tk.LEFT, padx=3)

        # 2. 自動読み込みステータスサマリーバー (上部カード)
        self.summary_frame = tk.Frame(self.root, bg="#1E293B", padx=14, pady=6)
        self.summary_frame.pack(fill=tk.X)

        btn_reload = tk.Button(self.summary_frame, text="🔄 設定を今すぐ再読込", bg="#2563EB", fg="white", font=("Meiryo", 8, "bold"), relief=tk.FLAT, padx=6, pady=2, cursor="hand2", command=self.reload_all_configs)
        btn_reload.pack(side=tk.RIGHT, padx=4)

        self.lbl_summary_acc = tk.Label(self.summary_frame, text="アカウント: 読込中...", font=("Meiryo", 9, "bold"), fg="#F8FAFC", bg="#1E293B")
        self.lbl_summary_acc.pack(side=tk.LEFT, padx=6)

        self.lbl_summary_mode = tk.Label(self.summary_frame, text="取得モード: -", font=("Meiryo", 9), fg="#93C5FD", bg="#1E293B")
        self.lbl_summary_mode.pack(side=tk.LEFT, padx=6)

        self.lbl_summary_interval = tk.Label(self.summary_frame, text="待機間隔: -", font=("Meiryo", 9), fg="#FDE047", bg="#1E293B")
        self.lbl_summary_interval.pack(side=tk.LEFT, padx=6)

        self.lbl_summary_target = tk.Label(self.summary_frame, text="ターゲット: -", font=("Meiryo", 9, "bold"), fg="#4ADE80", bg="#1E293B")
        self.lbl_summary_target.pack(side=tk.LEFT, padx=6)

        # 3. メインのタブコンテナ (ttk.Notebook)
        style = ttk.Style()
        style.configure("TNotebook.Tab", font=("Meiryo", 9, "bold"), padding=[10, 4])
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

        # --- タブ1: ⚡ 実行コントロール ＆ リアルタイム監視 ---
        self.tab_run = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_run, text="  ⚡ 実行＆監視  ")
        self._build_run_tab()

        # --- タブ2: 📋 アカウント設定 (アカウント情報.xlsx) ---
        self.tab_accounts = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_accounts, text="  📋 アカウント設定  ")
        self._build_accounts_tab()

        # --- タブ3: 🔍 キーワード＆URL＆文面 (アカウント名.xlsx) ---
        self.tab_targets = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_targets, text="  🔍 キーワード＆文面・AIプロンプト  ")
        self._build_targets_tab()

        # --- タブ4: 💾 送信履歴データベース (アカウント名.db) ---
        self.tab_db = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_db, text="  💾 送信履歴 (DB)  ")
        self._build_db_tab()

        # --- タブ5: 🛠️ システム診断＆単一EXE作成 ---
        self.tab_tools = ttk.Frame(self.notebook)
        self.notebook.add(self.tab_tools, text="  🛠️ システム診断＆EXE化  ")
        self._build_tools_tab()

    def _build_run_tab(self):
        # アクションボタンエリア
        ctrl_box = tk.LabelFrame(self.tab_run, text=" 🚀 ツール実行コントロール（一時停止・強制停止） ", font=("Meiryo", 9, "bold"), padx=10, pady=8)
        ctrl_box.pack(fill=tk.X, padx=8, pady=4)

        # 1段目: 主要実行・操作バー (大ボタン・絶対に途切れない横配置)
        row1 = tk.Frame(ctrl_box)
        row1.pack(fill=tk.X, pady=2)

        self.btn_run_main = tk.Button(
            row1,
            text="🚀 本番自動実行 (全件)",
            font=("Meiryo", 10, "bold"),
            bg="#2563EB",
            fg="white",
            padx=14,
            pady=8,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._start_main_process
        )
        self.btn_run_main.pack(side=tk.LEFT, padx=3)

        self.btn_run_test = tk.Button(
            row1,
            text="🧪 安全テスト (1件のみ)",
            font=("Meiryo", 10, "bold"),
            bg="#3B82F6",
            fg="white",
            padx=12,
            pady=8,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._start_test_process
        )
        self.btn_run_test.pack(side=tk.LEFT, padx=3)

        self.btn_stop = tk.Button(
            row1,
            text="🛑 強制停止",
            font=("Meiryo", 10, "bold"),
            bg="#EF4444",
            fg="white",
            padx=12,
            pady=8,
            relief=tk.FLAT,
            state=tk.DISABLED,
            cursor="hand2",
            command=self._stop_process
        )
        self.btn_stop.pack(side=tk.RIGHT, padx=3)

        self.btn_pause = tk.Button(
            row1,
            text="⏸️ 一時停止 (ウィンドウ保持)",
            font=("Meiryo", 10, "bold"),
            bg="#F59E0B",
            fg="white",
            padx=16,
            pady=8,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._toggle_pause_process
        )
        self.btn_pause.pack(side=tk.RIGHT, padx=4)

        # 2段目: 補助ツール・パッケージ作成バー
        row2 = tk.Frame(ctrl_box)
        row2.pack(fill=tk.X, pady=(6, 2))

        self.btn_run_setup = tk.Button(
            row2,
            text="⚡ 初回セットアップ",
            font=("Meiryo", 8),
            bg="#10B981",
            fg="white",
            padx=8,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._start_setup_process
        )
        self.btn_run_setup.pack(side=tk.LEFT, padx=3)

        self.btn_profile_launcher = tk.Button(
            row2,
            text="👤 Chromeプロファイル起動 (chrome_launcher)",
            font=("Meiryo", 8, "bold"),
            bg="#0284C7",
            fg="white",
            padx=10,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._start_profile_launcher_process
        )
        self.btn_profile_launcher.pack(side=tk.LEFT, padx=3)

        self.btn_build_dist = tk.Button(
            row2,
            text="📦 他PC配布用パッケージ作成 (解凍するだけで動く完全版)",
            font=("Meiryo", 8, "bold"),
            bg="#8B5CF6",
            fg="white",
            padx=10,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._start_build_dist_process
        )
        self.btn_build_dist.pack(side=tk.LEFT, padx=3)

        self.btn_reset_waits = tk.Button(
            row2,
            text="⏱️ 待機時間リセット",
            font=("Meiryo", 8, "bold"),
            bg="#EA580C",
            fg="white",
            padx=10,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._reset_wait_times_dialog
        )
        self.btn_reset_waits.pack(side=tk.RIGHT, padx=3)

        # 3段目: 別PC / VPS アカウント引っ越しバー (画面幅内に確実に両方表示)
        row3 = tk.Frame(ctrl_box)
        row3.pack(fill=tk.X, pady=(4, 2))

        self.btn_export_acc = tk.Button(
            row3,
            text="📤 アカウント書き出し (.zip)",
            font=("Meiryo", 8, "bold"),
            bg="#0F766E",
            fg="white",
            padx=12,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._export_account_zip_dialog
        )
        self.btn_export_acc.pack(side=tk.LEFT, padx=3)

        self.btn_import_acc = tk.Button(
            row3,
            text="📥 アカウント取り込み (.zip)",
            font=("Meiryo", 8, "bold"),
            bg="#0369A1",
            fg="white",
            padx=12,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._import_account_zip_dialog
        )
        self.btn_import_acc.pack(side=tk.LEFT, padx=3)

        lbl_mig_hint = tk.Label(
            row3,
            text="※ 別PC・VPS引っ越し用 (account_manifest.json ＋ profile のみ / Cookie・localStorage自動復元)",
            font=("Meiryo", 8),
            fg="#475569",
        )
        lbl_mig_hint.pack(side=tk.LEFT, padx=6)

        # 一時停止ステータスバナー（一時停止中に目立つ黄色・再開ボタン付き）
        self.pause_banner = tk.Frame(self.tab_run, bg="#FEF3C7", bd=1, relief=tk.SOLID, padx=10, pady=6)
        self.lbl_pause_banner = tk.Label(
            self.pause_banner,
            text="⏸️ 【一時停止中】ブラウザウィンドウを開いたまま保持しています。アカウント編集・設定確認後、「▶️ 処理を再開」ボタンを押してください。",
            font=("Meiryo", 9, "bold"),
            fg="#92400E",
            bg="#FEF3C7"
        )
        self.lbl_pause_banner.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.btn_resume_inline = tk.Button(
            self.pause_banner,
            text="▶️ 処理を再開する",
            font=("Meiryo", 9, "bold"),
            bg="#059669",
            fg="white",
            padx=12,
            pady=4,
            relief=tk.FLAT,
            cursor="hand2",
            command=self._toggle_pause_process
        )
        self.btn_resume_inline.pack(side=tk.RIGHT, padx=4)

        # 実行オプション設定行 (2段構成で見切れゼロ)
        self.opt_box = tk.Frame(self.tab_run, padx=4, pady=2)
        self.opt_box.pack(fill=tk.X, padx=8)

        opt_row1 = tk.Frame(self.opt_box)
        opt_row1.pack(fill=tk.X, pady=(0, 2))
        opt_row2 = tk.Frame(self.opt_box)
        opt_row2.pack(fill=tk.X, pady=(0, 2))

        prefs = {}
        if load_launcher_prefs is not None:
            try:
                prefs = load_launcher_prefs(self.base_dir)
            except Exception:
                prefs = {}

        saved_conc = int(prefs.get("max_concurrent", 1) or 1)
        if saved_conc < 1 or saved_conc > 20:
            saved_conc = 1
        self.var_concurrency = tk.IntVar(value=saved_conc)
        lbl_mode = tk.Label(opt_row1, text="🪟 窓数 (1~20窓):", font=("Meiryo", 8, "bold"), fg="#1E293B")
        lbl_mode.pack(side=tk.LEFT, padx=3)
        self.cb_conc = ttk.Combobox(opt_row1, textvariable=self.var_concurrency, values=list(range(1, 21)), width=4, state="readonly")
        self.cb_conc.pack(side=tk.LEFT, padx=2)
        self.cb_conc.bind("<<ComboboxSelected>>", self._on_change_concurrency)
        lbl_conc_sub = tk.Label(opt_row1, text="窓 (1=安全ローテ, 2〜20=同時並列・待機時枠譲渡)", font=("Meiryo", 8), fg="#475569")
        lbl_conc_sub.pack(side=tk.LEFT, padx=3)

        self.var_show_browser = tk.BooleanVar(value=bool(prefs.get("show_browser", True)))
        chk_show_browser = tk.Checkbutton(
            opt_row1,
            text="🖥️ 画面表示あり (推奨・OFFで非表示)",
            variable=self.var_show_browser,
            font=("Meiryo", 8, "bold"),
            fg="#1E40AF",
            command=self._on_toggle_show_browser,
        )
        chk_show_browser.pack(side=tk.LEFT, padx=6)

        self.var_low_spec = tk.BooleanVar(value=bool(prefs.get("low_spec_mode", False)))
        chk_low_spec = tk.Checkbutton(
            opt_row1,
            text="🪶 低スペPC超軽量モード (1窓固定・省メモリ・キャッシュ自動掃除)",
            variable=self.var_low_spec,
            font=("Meiryo", 8, "bold"),
            fg="#0F766E",
            command=self._on_toggle_low_spec,
        )
        chk_low_spec.pack(side=tk.LEFT, padx=6)
        if self.var_low_spec.get():
            self.var_concurrency.set(1)
            self.cb_conc.config(state="disabled")

        # 2段目: 検知・ログアウト対策 ON/OFF 切り替え
        lbl_guard_hdr = tk.Label(opt_row2, text="🛡️ 検知・ログアウト対策:", font=("Meiryo", 8, "bold"), fg="#334155")
        lbl_guard_hdr.pack(side=tk.LEFT, padx=(3, 4))

        self.var_simultaneous_guard = tk.BooleanVar(value=bool(prefs.get("simultaneous_guard", True)))
        chk_sim_guard = tk.Checkbutton(
            opt_row2,
            text="🔒 同時稼働ガード (重複・別PC衝突防止)",
            variable=self.var_simultaneous_guard,
            font=("Meiryo", 8),
            fg="#1E293B",
            command=self._on_toggle_simultaneous_guard,
        )
        chk_sim_guard.pack(side=tk.LEFT, padx=4)

        self.var_stealth_env_guard = tk.BooleanVar(value=bool(prefs.get("stealth_env_guard", True)))
        chk_stealth = tk.Checkbutton(
            opt_row2,
            text="🕵️ ステルス/環境整合 (JST固定・画面分散・WebRTC/WebDriver保護)",
            variable=self.var_stealth_env_guard,
            font=("Meiryo", 8),
            fg="#1E293B",
            command=self._on_toggle_stealth_env_guard,
        )
        chk_stealth.pack(side=tk.LEFT, padx=4)

        self._warmup_label_to_code = {
            "起動時＋待機中 (推奨)": "always",
            "起動時のみ (待機中OFF)": "startup_only",
            "待機中のみ (＋移行直後)": "wait_only",
            "移行直後のみ": "migration",
            "OFF": "off",
        }
        self._warmup_code_to_label = {v: k for k, v in self._warmup_label_to_code.items()}
        saved_warmup_code = str(prefs.get("startup_warmup_mode", "always") or "always").strip().lower()
        if saved_warmup_code not in self._warmup_code_to_label:
            saved_warmup_code = "always"
        self.var_warmup_label = tk.StringVar(value=self._warmup_code_to_label[saved_warmup_code])
        lbl_warmup = tk.Label(opt_row2, text="☕ ウォームアップ:", font=("Meiryo", 8, "bold"), fg="#7C2D12")
        lbl_warmup.pack(side=tk.LEFT, padx=(8, 2))
        self.cb_warmup = ttk.Combobox(
            opt_row2,
            textvariable=self.var_warmup_label,
            values=list(self._warmup_label_to_code.keys()),
            width=20,
            state="readonly",
        )
        self.cb_warmup.pack(side=tk.LEFT, padx=2)
        self.cb_warmup.bind("<<ComboboxSelected>>", self._on_change_warmup_mode)

        # 3段目: フリーズ対策の自動リカバリ監視
        opt_row3 = tk.Frame(self.opt_box)
        opt_row3.pack(fill=tk.X, pady=(0, 2))

        self.var_auto_recover = tk.BooleanVar(value=bool(prefs.get("auto_recover_enabled", True)))
        chk_auto_recover = tk.Checkbutton(
            opt_row3,
            text="🛟 フリーズ・異常停止時の自動再起動＆続き再開 (低スペックPC保護)",
            variable=self.var_auto_recover,
            font=("Meiryo", 8, "bold"),
            fg="#0369A1",
            command=self._on_toggle_auto_recover,
        )
        chk_auto_recover.pack(side=tk.LEFT, padx=3)

        self._freeze_label_to_sec = {
            "180秒(3分)": 180,
            "300秒(5分)": 300,
            "600秒(10分)": 600,
            "900秒(15分)": 900,
        }
        self._freeze_sec_to_label = {v: k for k, v in self._freeze_label_to_sec.items()}
        saved_freeze_sec = int(prefs.get("freeze_timeout_sec", 300) or 300)
        if saved_freeze_sec not in self._freeze_sec_to_label:
            saved_freeze_sec = 300
        self.var_freeze_timeout = tk.StringVar(value=self._freeze_sec_to_label[saved_freeze_sec])
        lbl_freeze = tk.Label(opt_row3, text="無応答検知:", font=("Meiryo", 8, "bold"), fg="#334155")
        lbl_freeze.pack(side=tk.LEFT, padx=(8, 2))
        self.cb_freeze = ttk.Combobox(
            opt_row3,
            textvariable=self.var_freeze_timeout,
            values=list(self._freeze_label_to_sec.keys()),
            width=12,
            state="readonly",
        )
        self.cb_freeze.pack(side=tk.LEFT, padx=2)
        self.cb_freeze.bind("<<ComboboxSelected>>", self._on_change_freeze_timeout)
        lbl_rec_note = tk.Label(opt_row3, text="(正常待機・一時停止中は誤検知なし / 送信済みはDB自動スキップ)", font=("Meiryo", 8), fg="#64748B")
        lbl_rec_note.pack(side=tk.LEFT, padx=4)

        self._manual_stop_requested = False
        self._auto_recover_generation = 0
        self._recovery_history = []

        # リアルタイムログターミナル
        log_box = tk.LabelFrame(self.tab_run, text=" 📜 リアルタイム実行ログ (GUI表示上限自動管理・全ログはlogフォルダに保存) ", font=("Meiryo", 9, "bold"), padx=6, pady=4)
        log_box.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        log_toolbar = tk.Frame(log_box)
        log_toolbar.pack(fill=tk.X, pady=2)

        lbl_tip = tk.Label(log_toolbar, text="※DM拒否はDB登録で次回スキップ / ログ画面はメモリ節約のため最新行のみ表示", font=("Meiryo", 8), fg="#64748B")
        lbl_tip.pack(side=tk.LEFT, padx=2)

        btn_clear_log = ttk.Button(log_toolbar, text="ログをクリア", command=self._clear_log)
        btn_clear_log.pack(side=tk.RIGHT, padx=2)

        self.log_text = scrolledtext.ScrolledText(log_box, wrap=tk.WORD, font=("Consolas", 9), bg="#0F172A", fg="#F8FAFC", insertbackground="white")
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.log_text.tag_config("SUCCESS", foreground="#4ADE80")
        self.log_text.tag_config("ERROR", foreground="#F87171")
        self.log_text.tag_config("WARN", foreground="#FDE047")
        self.log_text.tag_config("INFO", foreground="#60A5FA")

        self.log("【準備完了】設定ファイルを読み込み中...")

    def _build_accounts_tab(self):
        top_bar = tk.Frame(self.tab_accounts)
        top_bar.pack(fill=tk.X, padx=8, pady=(6, 2))

        tk.Label(top_bar, text="「アカウント情報.xlsx」から自動読み込みされたアカウント一覧", font=("Meiryo", 9, "bold")).pack(side=tk.LEFT)
        ttk.Button(top_bar, text="📗 Excelを開く", command=lambda: self._open_file("アカウント情報.xlsx")).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="🔄 再読込", command=self.reload_all_configs).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="🧹 キャッシュ掃除", command=self._clear_browser_cache).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="🔓 休止解除", command=self._clear_account_pause).pack(side=tk.RIGHT, padx=3)

        sub_bar = tk.Frame(self.tab_accounts)
        sub_bar.pack(fill=tk.X, padx=8, pady=(0, 3))
        ttk.Button(sub_bar, text="👤 Chromeプロファイル起動 (chrome_launcher)", command=self._start_profile_launcher_process).pack(side=tk.RIGHT, padx=3)
        ttk.Button(sub_bar, text="🔑 DMパスコード設定 (初回保存)", command=self._set_passcode_dialog).pack(side=tk.RIGHT, padx=3)
        ttk.Button(sub_bar, text="🌐 アカウント編集ブラウザ起動 (ウィンドウ保持)", command=self._start_edit_browser_process).pack(side=tk.RIGHT, padx=3)

        mig_bar = tk.Frame(self.tab_accounts)
        mig_bar.pack(fill=tk.X, padx=8, pady=(0, 4))
        ttk.Button(mig_bar, text="📤 アカウント書き出し (.zip)", command=self._export_account_zip_dialog).pack(side=tk.LEFT, padx=3)
        ttk.Button(mig_bar, text="📥 アカウント取り込み (.zip)", command=self._import_account_zip_dialog).pack(side=tk.LEFT, padx=3)
        tk.Label(mig_bar, text="※ 別PC・VPS引っ越し用 (account_manifest.json ＋ profile のみ / Cookie・localStorage自動復元)", font=("Meiryo", 8), fg="#475569").pack(side=tk.LEFT, padx=6)

        cols = ("アカウントID", "アカウントPW", "auth_token状態", "DMパスコード", "動作設定Excel", "稼働時間帯", "稼働状態", "設定モード", "ターゲット件数", "DM実行", "いいね実行", "フォロー実行", "リプライ実行", "引用RT実行")
        self.tree_acc = ttk.Treeview(self.tab_accounts, columns=cols, show="headings", height=8)
        for c in cols:
            self.tree_acc.heading(c, text=c)
            self.tree_acc.column(c, width=72, anchor=tk.CENTER)
        self.tree_acc.column("アカウントID", width=110, anchor=tk.W)
        self.tree_acc.column("アカウントPW", width=90, anchor=tk.CENTER)
        self.tree_acc.column("auth_token状態", width=95, anchor=tk.CENTER)
        self.tree_acc.column("DMパスコード", width=95, anchor=tk.CENTER)
        self.tree_acc.column("動作設定Excel", width=120, anchor=tk.W)
        self.tree_acc.column("稼働時間帯", width=95, anchor=tk.CENTER)
        self.tree_acc.column("稼働状態", width=115, anchor=tk.CENTER)
        self.tree_acc.column("設定モード", width=155, anchor=tk.W)
        self.tree_acc.column("ターゲット件数", width=78, anchor=tk.CENTER)

        scrollbar = ttk.Scrollbar(self.tab_accounts, orient=tk.VERTICAL, command=self.tree_acc.yview)
        self.tree_acc.configure(yscroll=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree_acc.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)
        self.tree_acc.bind("<Double-1>", lambda e: self._set_passcode_dialog())

    def _on_toggle_show_browser(self):
        enabled = bool(self.var_show_browser.get())
        if enabled:
            self.log("🖥️ 【画面表示 ON (推奨)】 通常ウィンドウで起動します（Bot検知回避に有効）。", tag="INFO")
        else:
            self.log("👻 【画面表示 OFF (ヘッドレス起動)】 画面非表示モードに切り替えました（※検知リスクが上がるため注意してください）。", tag="WARN")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"show_browser": enabled})
            except Exception:
                pass

    def _on_toggle_simultaneous_guard(self):
        enabled = bool(self.var_simultaneous_guard.get())
        if enabled:
            self.log("🔒 【同時稼働ガード ON】 同一アカウントの重複起動・別PC衝突を自動ブロックします。", tag="INFO")
        else:
            self.log("⚠️ 【同時稼働ガード OFF】 排他ロックチェックを無効化しました（複数環境での同時起動に注意してください）。", tag="WARN")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"simultaneous_guard": enabled})
            except Exception:
                pass

    def _on_toggle_stealth_env_guard(self):
        enabled = bool(self.var_stealth_env_guard.get())
        if enabled:
            self.log("🕵️ 【ステルス/環境整合 ON】 Asia/Tokyo固定・アカウント別画面サイズ分散・WebRTC漏洩防止・WebDriver隠蔽を有効化しました。", tag="INFO")
        else:
            self.log("ℹ️ 【ステルス/環境整合 OFF】 環境整合・JSステルス補強を無効化しました。", tag="INFO")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"stealth_env_guard": enabled})
            except Exception:
                pass

    def _on_change_warmup_mode(self, _event=None):
        lbl = self.var_warmup_label.get()
        code = self._warmup_label_to_code.get(lbl, "always")
        self.log(f"☕ 【ウォームアップ設定切替】 『{lbl}』に設定しました（ランダムインターバル待機中のタイムライン閲覧を含みます）。", tag="INFO")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"startup_warmup_mode": code})
            except Exception:
                pass

    def _on_toggle_low_spec(self):
        enabled = bool(self.var_low_spec.get())
        if enabled:
            self.var_concurrency.set(1)
            self.cb_conc.config(state="disabled")
            self.log("🪶 【低スペPC超軽量モード ON】 1窓固定・軽量Chromiumフラグ・キャッシュ自動掃除・60秒以上待機時ブラウザ自動終了を有効化しました。", tag="INFO")
        else:
            self.cb_conc.config(state="readonly")
            self.log("ℹ️ 【低スペPC超軽量モード OFF】 通常Chrome環境に戻しました（重要アカウント・移行直後はOFF推奨）。", tag="INFO")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"low_spec_mode": enabled})
            except Exception:
                pass

    def _on_toggle_auto_recover(self):
        enabled = bool(self.var_auto_recover.get())
        if enabled:
            sec = self._get_freeze_timeout_sec()
            self.log(f"🛟 【自動リカバリ ON】 無応答（{sec}秒）または異常停止時に固まったブラウザごと強制終了→自動再起動します。", tag="INFO")
        else:
            self.log("ℹ️ 【自動リカバリ OFF】 フリーズ・異常停止時の自動再起動を無効化しました。", tag="WARN")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"auto_recover_enabled": enabled})
            except Exception:
                pass

    def _on_change_concurrency(self, _event=None):
        try:
            conc = max(1, min(20, int(self.var_concurrency.get() or 1)))
        except Exception:
            conc = 1
        self.log(f"🪟 【同時窓数変更】 {conc}窓モードに設定しました（次回起動時も引き継ぎます）。", tag="INFO")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"max_concurrent": conc, "max_concurrent_pinned": True})
            except Exception:
                pass

    def _on_change_freeze_timeout(self, _event=None):
        lbl = self.var_freeze_timeout.get()
        sec = self._freeze_label_to_sec.get(lbl, 300)
        self.log(f"⏱️ 【無応答検知時間変更】 『{lbl}』に設定しました（正常待機・一時停止中は監視タイマーが自動リセットされます）。", tag="INFO")
        if save_launcher_prefs is not None:
            try:
                save_launcher_prefs(self.base_dir, {"freeze_timeout_sec": sec})
            except Exception:
                pass

    def _get_freeze_timeout_sec(self) -> int:
        try:
            lbl = getattr(self, "var_freeze_timeout", tk.StringVar(value="300秒(5分)")).get()
            return int(getattr(self, "_freeze_label_to_sec", {}).get(lbl, 300))
        except Exception:
            return 300

    def _reset_wait_times_dialog(self):
        if reset_wait_times_state is None or get_wait_status_summary is None:
            messagebox.showinfo("案内", "待機状態管理モジュールが見つかりません。", parent=self.root)
            return

        summary = {}
        try:
            summary = get_wait_status_summary(self.base_dir)
        except Exception as e:
            summary = {}
            self.log(f"⚠️ 待機状態取得エラー: {e}", tag="WARN")

        acc_waits = summary.get("active_account_waits") or {}
        pend_waits = summary.get("active_pending_waits") or {}
        all_wait_secs = [float(v) for v in acc_waits.values() if isinstance(v, (int, float))] + [
            float(v.get("remaining_sec") or 0.0) for v in pend_waits.values() if isinstance(v, dict)
        ]
        near_wait = min(all_wait_secs) if all_wait_secs else None
        del_cnt = int(summary.get("delete_pending_total") or 0)
        del_due = int(summary.get("delete_due_now") or 0)
        near_del = summary.get("earliest_delete_remaining_sec")
        next_del_sample = str(summary.get("next_delete_sample") or "")
        prog_cnt = int(summary.get("mode_progress_count") or 0)
        cur_cnt = int(summary.get("resume_cursor_count") or 0)
        paused_cnt = int(summary.get("paused_accounts") or 0)

        dlg = tk.Toplevel(self.root)
        dlg.title("⏱️ 待機時間リセット（再開引継ぎ状態の管理）")
        dlg.geometry("560x430")
        dlg.transient(self.root)
        dlg.grab_set()

        frm = tk.Frame(dlg, padx=16, pady=12)
        frm.pack(fill=tk.BOTH, expand=True)

        tk.Label(
            frm,
            text="再起動時に自動引き継ぎされる待機時間・削除予約・途中再開位置を確認してリセットできます。",
            font=("Meiryo", 9, "bold"),
            wraplength=520,
            justify=tk.LEFT,
        ).pack(anchor="w", pady=(0, 8))

        status_box = tk.LabelFrame(frm, text=" 📊 現在の保存済み引継ぎ状態 ", font=("Meiryo", 9, "bold"), padx=10, pady=8)
        status_box.pack(fill=tk.X, pady=(0, 10))

        near_w_txt = f"（最短あと{int(round(near_wait))}秒）" if near_wait is not None else ""
        if del_due > 0:
            near_d_txt = f"（期限到来 {del_due}件・即実行可能）"
        elif near_del is not None:
            sample_suf = f" / {next_del_sample}" if next_del_sample else ""
            near_d_txt = f"（最短あと{int(round(near_del))}秒{sample_suf}）"
        else:
            near_d_txt = ""
        status_lines = [
            f"・アカウント実行間隔待機: {len(acc_waits)}件 / 送信間・連続待機引継ぎ: {len(pend_waits)}件 {near_w_txt}",
            f"・途中モード/残ターゲット引継ぎ: {max(prog_cnt, cur_cnt)}件",
            f"・自動削除/解除 待機対象: {del_cnt}件 {near_d_txt}",
            f"・自動休止中アカウント: {paused_cnt}件",
        ]
        tk.Label(status_box, text="\n".join(status_lines), font=("Meiryo", 8), justify=tk.LEFT, fg="#1E293B").pack(anchor="w")

        opt_box = tk.LabelFrame(frm, text=" 🔧 リセットする項目を選択 ", font=("Meiryo", 9, "bold"), padx=10, pady=8)
        opt_box.pack(fill=tk.X, pady=(0, 10))

        var_acc_wait = tk.BooleanVar(value=True)
        var_del_wait = tk.BooleanVar(value=True)
        var_cursors = tk.BooleanVar(value=False)
        var_health = tk.BooleanVar(value=False)
        var_clear_del_targets = tk.BooleanVar(value=False)

        ttk.Checkbutton(
            opt_box,
            text="実行間隔・送信間ランダム待機・連続処理待機をリセット（待機0秒で即開始可能に）",
            variable=var_acc_wait,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="削除待機時間のみリセット（削除対象は維持したまま待機時間を0秒＝即削除対象に）",
            variable=var_del_wait,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="URL・検索・話題の巡回順や途中モード再開位置もリセット（最初から選び直す）",
            variable=var_cursors,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="エラーによる自動休止状態（サーキットブレーカー）も解除",
            variable=var_health,
        ).pack(anchor="w", pady=2)
        ttk.Checkbutton(
            opt_box,
            text="削除待機対象（自動削除・解除予約キュー）自体をすべて取り消す（※通常はOFF推奨）",
            variable=var_clear_del_targets,
        ).pack(anchor="w", pady=(6, 2))

        note_lbl = tk.Label(
            frm,
            text="※ 実行中の待機ループ中にリセットすると、現在の待機を即中断して次の処理へ進みます。\n※ 送信履歴（重複防止DB）は維持されるため同じ相手への二重送信は起きません。",
            font=("Meiryo", 8),
            fg="#475569",
            justify=tk.LEFT,
        )
        note_lbl.pack(anchor="w", pady=(0, 10))

        btn_row = tk.Frame(frm)
        btn_row.pack(fill=tk.X)

        def _execute_reset():
            do_acc = bool(var_acc_wait.get())
            do_del = bool(var_del_wait.get())
            do_cur = bool(var_cursors.get())
            do_hp = bool(var_health.get())
            do_clr_del = bool(var_clear_del_targets.get())
            if not any([do_acc, do_del, do_cur, do_hp, do_clr_del]):
                messagebox.showinfo("案内", "リセットする項目を1つ以上選択してください。", parent=dlg)
                return
            if do_clr_del:
                if not messagebox.askyesno(
                    "削除対象取り消し確認",
                    "自動削除・解除の待機対象そのものをすべて取り消しますか？\n（対象を残したまま待機時間だけ0秒にしたい場合は「削除待機時間のみリセット」のみONにしてください）",
                    parent=dlg,
                ):
                    return
            try:
                res = reset_wait_times_state(
                    self.base_dir,
                    reset_account_waits=do_acc,
                    reset_delete_waits=do_del,
                    reset_cursors=do_cur,
                    reset_health_pauses=do_hp,
                    clear_delete_targets=do_clr_del,
                )
            except Exception as exc:
                messagebox.showerror("リセットエラー", f"待機時間リセットに失敗しました:\n{exc}", parent=dlg)
                return

            msg_parts = []
            if do_acc:
                msg_parts.append(f"アカウント・途中待機 {int(res.get('cleared_account_waits', 0)) + int(res.get('cleared_pending_waits', 0))}件リセット")
            if do_del and not do_clr_del:
                msg_parts.append(f"削除待機時間 {int(res.get('reset_delete_waits', 0))}件を0秒化(対象維持)")
            if do_cur:
                msg_parts.append(f"URL/検索・再開位置 {int(res.get('cleared_cursor_meta', 0))}件＋途中位置リセット")
            if do_hp:
                msg_parts.append(f"自動休止解除 {int(res.get('cleared_pauses', 0))}件")
            if do_clr_del:
                msg_parts.append(f"削除待機対象取り消し {int(res.get('cleared_delete_targets', 0))}件")

            summary_msg = " / ".join(msg_parts) if msg_parts else "リセット完了"
            self.log(f"⏱️ 【待機時間リセット実行】 {summary_msg}", tag="SUCCESS")
            dlg.destroy()
            self.reload_all_configs()
            messagebox.showinfo("待機時間リセット完了", f"以下のリセットを完了しました:\n\n" + "\n".join(f"・{p}" for p in msg_parts), parent=self.root)

        tk.Button(
            btn_row,
            text="⏱️ 選択項目をリセット実行",
            font=("Meiryo", 9, "bold"),
            bg="#EA580C",
            fg="white",
            padx=14,
            pady=6,
            relief=tk.FLAT,
            cursor="hand2",
            command=_execute_reset,
        ).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btn_row, text="キャンセル", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)

    def _clear_browser_cache(self):
        try:
            from browser_controller import cleanup_all_profiles_cache
        except Exception as e:
            messagebox.showerror("エラー", f"キャッシュ掃除モジュールの読込に失敗しました: {e}", parent=self.root)
            return

        if self.running_process:
            if not messagebox.askyesno("確認", "現在プロセスが実行中です。\n使用中のプロファイルファイルは自動スキップされますが、キャッシュ掃除を実行しますか？", parent=self.root):
                return

        prof_cnt, freed_bytes, file_cnt = cleanup_all_profiles_cache(self.base_dir)
        freed_mb = freed_bytes / (1024 * 1024)
        self.log(f"🧹 【キャッシュ手動掃除完了】 {prof_cnt}プロファイルから {freed_mb:.1f} MB ({file_cnt}ファイル) の不要キャッシュを削除しました（Cookie・ログイン情報保持）。", tag="SUCCESS")
        messagebox.showinfo(
            "キャッシュ掃除完了",
            f"対象プロファイル数: {prof_cnt}件\n削除ファイル数: {file_cnt}件\n削減容量: {freed_mb:.1f} MB\n\n※Xログイン状態 (Cookie・暗号化DM鍵) は完全に保持されています。",
            parent=self.root,
        )

    def _clear_account_pause(self):
        if AccountHealthManager is None:
            messagebox.showinfo("案内", "健全性管理モジュールが見つかりません。", parent=self.root)
            return
        hm = AccountHealthManager(self.base_dir)
        selected = self.tree_acc.selection()
        if selected:
            acc_id = str(self.tree_acc.item(selected[0])["values"][0]).strip().lstrip("@")
            if hm.clear_pause(acc_id):
                self.log(f"🔓 アカウント [@{acc_id}] の一時休止状態を解除しました。", tag="SUCCESS")
                messagebox.showinfo("休止解除", f"アカウント @{acc_id} の自動休止を解除しました。", parent=self.root)
            else:
                messagebox.showinfo("案内", f"アカウント @{acc_id} は休止状態ではありませんでした。", parent=self.root)
        else:
            if messagebox.askyesno("一括解除確認", "休止中の全アカウントの自動休止状態を解除しますか？", parent=self.root):
                cnt = hm.clear_all_pauses()
                self.log(f"🔓 一時休止中の {cnt} 件のアカウントを解除しました。", tag="SUCCESS")
                messagebox.showinfo("休止解除完了", f"{cnt}件のアカウントの休止状態を解除しました。", parent=self.root)
        self.reload_all_configs()

    def _set_passcode_dialog(self):
        selected = self.tree_acc.selection()
        default_acc = ""
        if selected:
            default_acc = str(self.tree_acc.item(selected[0])["values"][0]).strip().lstrip("@")
        elif self.accounts_data:
            default_acc = str(self.accounts_data[0].get("アカウントID", "")).strip().lstrip("@")
        
        acc_input = simpledialog.askstring("アカウント指定", "暗号化DMパスコードを設定するアカウントID (@不要):", initialvalue=default_acc, parent=self.root)
        if not acc_input:
            return
        clean_acc = acc_input.strip().lstrip("@")
        
        cur_p = ""
        try:
            from db_manager import get_saved_passcodes
            cur_p = get_saved_passcodes(self.base_dir).get(clean_acc, "")
        except Exception:
            pass
        
        pass_input = simpledialog.askstring("暗号化DMパスコード設定", f"アカウント @{clean_acc} の暗号化DMパスコード（数字4桁）を入力してください:\n\n※一度入力すると自動保存され、次回以降の入力は不要になります。", initialvalue=cur_p, parent=self.root)
        if pass_input is not None:
            clean_p = pass_input.strip()
            if clean_p:
                try:
                    from db_manager import save_account_passcode, update_excel_passcode
                    save_account_passcode(self.base_dir, clean_acc, clean_p)
                    update_excel_passcode(self.base_dir, clean_acc, clean_p)
                    messagebox.showinfo("保存完了", f"アカウント @{clean_acc} のDMパスコードを保存しました！\n次回以降は完全自動で解除されます。", parent=self.root)
                    self.reload_all_configs()
                except Exception as e:
                    messagebox.showerror("エラー", f"保存に失敗しました: {e}", parent=self.root)

    def _collect_exportable_accounts(self) -> list[dict]:
        """アカウント情報.xlsx と browser_profiles/ の両方から書き出し候補一覧を取得"""
        items = []
        seen = set()
        for acc in getattr(self, "accounts_data", []) or []:
            raw_id = ""
            for k, v in acc.items():
                if k and v is not None and str(v).strip():
                    kc = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                    if any(m in kc for m in ("アカウントid", "アカウント名", "ユーザー名", "アカウント", "id")):
                        raw_id = str(v).strip()
                        break
            clean = normalize_screen_name(raw_id) or sanitize_filename(raw_id)
            if clean and clean.lower() not in seen:
                seen.add(clean.lower())
                pdir = os.path.join(self.base_dir, "browser_profiles", sanitize_filename(clean))
                has_ps = os.path.isfile(os.path.join(pdir, "portable_session.json"))
                items.append({
                    "account_id": raw_id or clean,
                    "clean_id": clean,
                    "account_row": acc,
                    "has_profile": os.path.isdir(pdir),
                    "has_portable_session": has_ps,
                })

        for folder_root in ("browser_profiles", "chrome_profiles"):
            p_root = os.path.join(self.base_dir, folder_root)
            if not os.path.isdir(p_root):
                continue
            try:
                for entry in sorted(os.listdir(p_root)):
                    ep = os.path.join(p_root, entry)
                    if os.path.isdir(ep) and entry.lower() not in seen:
                        seen.add(entry.lower())
                        has_ps = os.path.isfile(os.path.join(ep, "portable_session.json"))
                        items.append({
                            "account_id": entry,
                            "clean_id": entry,
                            "account_row": {},
                            "has_profile": True,
                            "has_portable_session": has_ps,
                        })
            except Exception:
                pass
        return items

    def _export_account_zip_dialog(self):
        """📤 アカウント書き出し (.zip) ダイアログ"""
        if export_account_package is None:
            messagebox.showerror("エラー", "アカウント書き出しモジュールの読み込みに失敗しました。", parent=self.root)
            return

        if self.running_process:
            if not messagebox.askyesno(
                "ツール実行中の確認",
                "現在ツールまたはブラウザが実行中です。\n\n"
                "セッションの保存漏れやロック競合を防ぐため、停止またはブラウザを閉じた状態での書き出しを推奨します。\n"
                "このまま安全なファイルコピー（ロックファイル除外）で続行しますか？",
                parent=self.root,
            ):
                return

        candidates = self._collect_exportable_accounts()
        if not candidates:
            messagebox.showinfo(
                "案内",
                "書き出し可能なアカウントが見つかりません。\n「アカウント情報.xlsx」へアカウントを追加するか、プロファイルを作成してください。",
                parent=self.root,
            )
            return

        chosen = None
        selected = self.tree_acc.selection()
        if selected:
            sel_id = str(self.tree_acc.item(selected[0])["values"][0]).strip()
            sel_clean = normalize_screen_name(sel_id).lower() or sel_id.lower()
            for c in candidates:
                if c["clean_id"].lower() == sel_clean or c["account_id"].lower() == sel_id.lower():
                    chosen = c
                    break

        if chosen is None and len(candidates) == 1:
            chosen = candidates[0]

        if chosen is None:
            picker = tk.Toplevel(self.root)
            picker.title("📤 書き出すアカウントを選択")
            picker.geometry("480x360")
            picker.transient(self.root)
            picker.grab_set()

            tk.Label(
                picker,
                text="別PC / VPSへ引っ越し（書き出し）するアカウントを選択してください:",
                font=("Meiryo", 9, "bold"),
                pady=8,
            ).pack(anchor="w", padx=12)

            lb = tk.Listbox(picker, font=("Meiryo", 9), height=11, exportselection=False)
            lb.pack(fill=tk.BOTH, expand=True, padx=12, pady=4)
            for c in candidates:
                ps_badge = "✅ ポータブルセッション有" if c["has_portable_session"] else ("📁 プロファイル有" if c["has_profile"] else "📄 Excel設定のみ")
                lb.insert(tk.END, f"@{c['clean_id']}  [{ps_badge}]")
            lb.selection_set(0)

            picked_holder = {"item": None}

            def _on_ok():
                sel_idxs = lb.curselection()
                if not sel_idxs:
                    return
                picked_holder["item"] = candidates[sel_idxs[0]]
                picker.destroy()

            lb.bind("<Double-1>", lambda e: _on_ok())
            btn_f = tk.Frame(picker, pady=8)
            btn_f.pack(fill=tk.X, padx=12)
            tk.Button(btn_f, text="キャンセル", width=12, command=picker.destroy).pack(side=tk.RIGHT, padx=4)
            tk.Button(
                btn_f,
                text="このアカウントを書き出す",
                bg="#0F766E",
                fg="white",
                font=("Meiryo", 9, "bold"),
                padx=12,
                pady=4,
                relief=tk.FLAT,
                command=_on_ok,
            ).pack(side=tk.RIGHT, padx=4)

            self.root.wait_window(picker)
            chosen = picked_holder["item"]
            if chosen is None:
                return

        acc_id = chosen["account_id"]
        clean_id = chosen["clean_id"]

        if has_profile_active_locks is not None:
            active_locks = has_profile_active_locks(self.base_dir, clean_id)
            if active_locks:
                if not messagebox.askyesno(
                    "ブラウザ稼働中の可能性",
                    f"アカウント @{clean_id} のプロファイルにロックファイルが見つかりました。\n"
                    "ブラウザがまだ開いている場合は閉じてから書き出すことを推奨します。\n\n"
                    "ロックファイルを除外してこのまま書き出しを続行しますか？",
                    parent=self.root,
                ):
                    return

        default_name = f"{clean_id}_portable_{time.strftime('%Y%m%d_%H%M')}.zip"
        dest_zip = filedialog.asksaveasfilename(
            title=f"アカウント書き出し (.zip) - @{clean_id}",
            initialdir=self.base_dir,
            initialfile=default_name,
            defaultextension=".zip",
            filetypes=[("ZIPアーカイブ (*.zip)", "*.zip"), ("すべてのファイル", "*.*")],
            parent=self.root,
        )
        if not dest_zip:
            return

        try:
            res = export_account_package(
                self.base_dir,
                acc_id,
                dest_zip,
                account_row=chosen.get("account_row") or None,
            )
            size_mb = res["zip_size_bytes"] / (1024 * 1024)
            ps_msg = (
                f"✅ あり (Cookie {res['cookie_count']}件 / localStorage {res['origin_count']}サイト)"
                if res["has_portable_session"]
                else "⚠️ 未生成（別PCで再ログイン防止のため、1度ツール/編集ブラウザでログイン確認後の書き出しを推奨）"
            )
            self.log(
                f"📤 【アカウント書き出し完了】 @{res['clean_id']} -> {os.path.basename(dest_zip)} ({size_mb:.2f} MB / Cookie:{res['cookie_count']}件 / account_manifest.json + profile)",
                tag="SUCCESS",
            )
            messagebox.showinfo(
                "📤 アカウント書き出し完了",
                f"アカウント: @{res['clean_id']}\n"
                f"保存先: {res['zip_path']}\n"
                f"ZIPサイズ: {size_mb:.2f} MB\n\n"
                f"書き出し内容: account_manifest.json ＋ profile のみ\n"
                f"ポータブルセッション: {ps_msg}\n"
                f"プロファイルファイル: {res['profile_file_count']}件（キャッシュ・ロック除外済み）",
                parent=self.root,
            )
        except Exception as e:
            self.log(f"❌ アカウント書き出しエラー: {e}", tag="ERROR")
            messagebox.showerror("書き出しエラー", f"アカウントの書き出しに失敗しました:\n{e}", parent=self.root)

    def _import_account_zip_dialog(self):
        """📥 アカウント取り込み (.zip) ダイアログ"""
        if inspect_account_package is None or import_account_package is None:
            messagebox.showerror("エラー", "アカウント取り込みモジュールの読み込みに失敗しました。", parent=self.root)
            return

        zip_path = filedialog.askopenfilename(
            title="📥 取り込むアカウントZIP (.zip) を選択",
            initialdir=self.base_dir,
            filetypes=[("ZIPアーカイブ (*.zip)", "*.zip"), ("すべてのファイル", "*.*")],
            parent=self.root,
        )
        if not zip_path:
            return

        try:
            preview = inspect_account_package(zip_path, base_dir=self.base_dir)
        except Exception as e:
            self.log(f"❌ ZIP検証エラー ({os.path.basename(zip_path)}): {e}", tag="ERROR")
            messagebox.showerror("ZIP読み込み・検証エラー", f"選択されたZIPファイルを取り込めません:\n\n{e}", parent=self.root)
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("📥 アカウント取り込みプレビューと確認")
        dlg.geometry("540x430")
        dlg.transient(self.root)
        dlg.grab_set()

        tk.Label(
            dlg,
            text=f"アカウント @{preview['clean_id']} の取り込み確認",
            font=("Meiryo", 11, "bold"),
            fg="#0F172A",
            pady=8,
        ).pack(anchor="w", padx=14)

        info_frame = tk.LabelFrame(dlg, text=" 📋 ZIPマニフェスト詳細 ", font=("Meiryo", 9, "bold"), padx=10, pady=8)
        info_frame.pack(fill=tk.BOTH, expand=True, padx=14, pady=4)

        ps_txt = (
            f"✅ あり (Cookie {preview['cookie_count']}件 / localStorage {preview['origin_count']}サイト)"
            if preview["has_portable_session"]
            else "⚠️ なし (portable_session.json 未同梱)"
        )
        conflicts = preview.get("conflicts", {})
        conflict_list = []
        if conflicts.get("existing_profile"):
            conflict_list.append("ブラウザプロファイル")
        if conflicts.get("existing_account_row"):
            conflict_list.append("アカウント情報.xlsxの行")

        details = [
            f"アカウントID: @{preview['clean_id']}  (元設定: {preview['account_id']})",
            f"書き出し日時: {preview['exported_at'] or '不明'}  /  元環境: {preview['source_hostname'] or '不明'}",
            "取り込み対象: account_manifest.json ＋ profile のみ",
            f"ポータブルセッション: {ps_txt}",
            f"プロファイル同梱数: {preview['profile_entries']} ファイル",
            f"設定行データ: {'あり (アカウント情報.xlsxへUpsert)' if preview['has_account_row'] else 'IDのみ追加'}  /  DMパスコード: {'あり' if preview['has_passcode'] else 'なし'}",
            "",
            "※ 取り込み時に旧PCのDPAPI Cookiesとロックファイルは自動除去され、",
            "   次回起動時に新しいPC/VPS環境へ自動再バインド (.portable_needs_rebind) されます。",
        ]
        if conflict_list:
            details.append(f"⚠️ 既存データ検出: {', '.join(conflict_list)}")

        txt_prev = scrolledtext.ScrolledText(info_frame, font=("Meiryo", 9), height=11, wrap=tk.WORD, bg="#F8FAFC")
        txt_prev.insert("1.0", "\n".join(details))
        txt_prev.config(state=tk.DISABLED)
        txt_prev.pack(fill=tk.BOTH, expand=True)

        var_overwrite = tk.BooleanVar(value=True)
        tk.Checkbutton(
            dlg,
            text="既存アカウントのプロファイル・アカウント情報.xlsxの行がある場合は上書き更新する（推奨）",
            variable=var_overwrite,
            font=("Meiryo", 9, "bold" if conflict_list else "normal"),
            fg="#B45309" if conflict_list else "#1E293B",
        ).pack(anchor="w", padx=14, pady=(6, 4))

        confirmed = {"ok": False}

        def _do_confirm():
            confirmed["ok"] = True
            dlg.destroy()

        btn_bar = tk.Frame(dlg, pady=10)
        btn_bar.pack(fill=tk.X, padx=14)
        tk.Button(btn_bar, text="キャンセル", width=12, command=dlg.destroy).pack(side=tk.RIGHT, padx=4)
        tk.Button(
            btn_bar,
            text="📥 取り込みを実行する",
            bg="#0369A1",
            fg="white",
            font=("Meiryo", 9, "bold"),
            padx=14,
            pady=5,
            relief=tk.FLAT,
            cursor="hand2",
            command=_do_confirm,
        ).pack(side=tk.RIGHT, padx=4)

        self.root.wait_window(dlg)
        if not confirmed["ok"]:
            return

        try:
            res = import_account_package(
                self.base_dir,
                zip_path,
                overwrite_existing=bool(var_overwrite.get()),
            )
            self.reload_all_configs()
            upsert_map = {
                "inserted": "新規追記",
                "updated": "既存行を上書き更新",
                "skipped_existing": "既存行を保持 (スキップ)",
                "no_data": "変更なし",
            }
            upsert_lbl = upsert_map.get(res["excel_upsert_status"], res["excel_upsert_status"])
            ps_disp = (
                f"✅ 復元待機 (Cookie {res['cookie_count']}件 / localStorage {res['origin_count']}サイト)"
                if res["has_portable_session"]
                else "⚠️ なし"
            )
            self.log(
                f"📥 【アカウント取り込み完了】 @{res['clean_id']} (account_manifest.json + profile / Excel:{upsert_lbl} / Profile:{res['profile_files_restored']}件 / 再バインド予約:{'ON' if res['rebind_scheduled'] else 'OFF'})",
                tag="SUCCESS",
            )
            messagebox.showinfo(
                "📥 アカウント取り込み完了",
                f"アカウント @{res['clean_id']} の取り込みが完了しました！\n\n"
                f"・取り込み対象: account_manifest.json ＋ profile のみ\n"
                f"・ポータブルセッション: {ps_disp}\n"
                f"・自動再バインド予約: {'✅ 設定済み (.portable_needs_rebind)' if res['rebind_scheduled'] else '未設定'}\n"
                f"・初回ウォームアップ予約: {'✅ 設定済み (.portable_needs_warmup)' if res.get('warmup_scheduled') else '未設定'}\n"
                f"・プロファイル復元: {res['profile_files_restored']}件 (旧DPAPI削除: {res['dpapi_removed_count']}件)\n"
                f"・アカウント情報.xlsx: {upsert_lbl}\n"
                f"・DMパスコード復元: {'あり' if res['passcode_restored'] else 'なし'}\n\n"
                "※ 次回このアカウントでブラウザを起動すると、新しいPC/VPS向けにCookieとlocalStorageが自動復元・再保存され、初回ウォームアップが実行されます。",
                parent=self.root,
            )
        except Exception as e:
            self.log(f"❌ アカウント取り込みエラー: {e}", tag="ERROR")
            messagebox.showerror("取り込みエラー", f"アカウントの取り込み中にエラーが発生しました:\n\n{e}", parent=self.root)

    def _build_targets_tab(self):
        # 各シート用サブタブ (検索キーワード / URLリスト / 送信文面＆AIプロンプト)
        sub_nb = ttk.Notebook(self.tab_targets)
        sub_nb.pack(fill=tk.BOTH, expand=True, padx=4, pady=4)

        # サブタブ1: 検索キーワード (命令別: DM / リプライ / 引用RT)
        frame_kw = ttk.Frame(sub_nb)
        sub_nb.add(frame_kw, text=" 🔍 検索キーワード ")
        cols_kw = ("命令", "検索キーワード", "検索種別")
        self.tree_kw = ttk.Treeview(frame_kw, columns=cols_kw, show="headings")
        for c in cols_kw:
            self.tree_kw.heading(c, text=c)
            self.tree_kw.column(c, width=180)
        self.tree_kw.column("命令", width=100)
        self.tree_kw.pack(fill=tk.BOTH, expand=True)

        # サブタブ2: リプライURL & フォローURL (命令別: DM / リプライ / 引用RT)
        frame_url = ttk.Frame(sub_nb)
        sub_nb.add(frame_url, text=" 🌐 URLリスト (リプライ/フォロー) ")
        cols_u = ("命令", "種別", "URL", "備考")
        self.tree_urls = ttk.Treeview(frame_url, columns=cols_u, show="headings")
        for c in cols_u:
            self.tree_urls.heading(c, text=c)
            self.tree_urls.column(c, width=110)
        self.tree_urls.column("命令", width=95)
        self.tree_urls.column("URL", width=360)
        self.tree_urls.pack(fill=tk.BOTH, expand=True)

        # サブタブ3: DM内容 & リプライ内容 & AIプロンプト
        frame_msg = ttk.Frame(sub_nb)
        sub_nb.add(frame_msg, text=" ✉️ 送信文面＆AIプロンプト ")

        ft_panel = tk.LabelFrame(
            frame_msg,
            text=" 📌 固定文章モード設定（AI生成ON時は末尾結合 / OFF時は固定文章シートから引用 → 即Excel保存） ",
            font=("Meiryo", 8, "bold"),
            padx=8,
            pady=6,
            bg="#FFFBEB",
            fg="#92400E",
        )
        ft_panel.pack(fill=tk.X, padx=6, pady=(6, 4))

        ft_header = tk.Frame(ft_panel, bg="#FFFBEB")
        ft_header.pack(fill=tk.X, pady=(0, 4))
        self._lbl_ft_target_file = tk.Label(
            ft_header,
            text="対象Excel: 読込中...",
            font=("Meiryo", 8, "bold"),
            bg="#FFFBEB",
            fg="#1E293B",
        )
        self._lbl_ft_target_file.pack(side=tk.LEFT)
        ttk.Button(
            ft_header,
            text="📘 Excelを開く",
            command=lambda: self._open_file(getattr(self, "current_target_file_name", "アカウント名.xlsx")),
        ).pack(side=tk.RIGHT, padx=2)
        ttk.Button(ft_header, text="🔄 再読込", command=self.reload_all_configs).pack(side=tk.RIGHT, padx=2)

        ft_btn_row = tk.Frame(ft_panel, bg="#FFFBEB")
        ft_btn_row.pack(fill=tk.X)

        self._ft_mode_buttons = {}
        for kind_key, kind_label in [("dm", "✉️ DM"), ("reply", "💬 リプライ"), ("quote", "🔁 引用RT")]:
            grp = tk.Frame(ft_btn_row, bg="#FFFFFF", bd=1, relief=tk.SOLID, padx=6, pady=3)
            grp.pack(side=tk.LEFT, padx=(0, 8))
            tk.Label(grp, text=f"{kind_label}:", font=("Meiryo", 8, "bold"), bg="#FFFFFF", fg="#334155").pack(side=tk.LEFT, padx=(0, 4))
            self._ft_mode_buttons[kind_key] = {}
            for m_key, m_label in [("off", "OFF"), ("sequential", "順番"), ("random", "ランダム")]:
                btn = tk.Button(
                    grp,
                    text=m_label,
                    font=("Meiryo", 8, "bold"),
                    padx=8,
                    pady=2,
                    relief=tk.FLAT,
                    cursor="hand2",
                    command=lambda ak=kind_key, mv=m_key: self._set_fixed_text_mode_from_gui(ak, mv),
                )
                btn.pack(side=tk.LEFT, padx=1)
                self._ft_mode_buttons[kind_key][m_key] = btn

        tf_panel = tk.LabelFrame(
            frame_msg,
            text=" 🎯 ターゲット自動選別・AIフィルタ（ボタンで切替 → 即Excel保存） ",
            font=("Meiryo", 8, "bold"),
            padx=8,
            pady=6,
            bg="#EFF6FF",
            fg="#1E3A8A",
        )
        tf_panel.pack(fill=tk.X, padx=6, pady=(0, 4))

        tf_top = tk.Frame(tf_panel, bg="#EFF6FF")
        tf_top.pack(fill=tk.X)

        tf_btn_grp = tk.Frame(tf_top, bg="#FFFFFF", bd=1, relief=tk.SOLID, padx=6, pady=3)
        tf_btn_grp.pack(side=tk.LEFT, padx=(0, 8))
        tk.Label(tf_btn_grp, text="選別モード:", font=("Meiryo", 8, "bold"), bg="#FFFFFF", fg="#334155").pack(side=tk.LEFT, padx=(0, 4))
        self._tf_mode_buttons = {}
        for m_val, m_lbl in [("off", "0: OFF"), ("filter_and_run", "1: 判定して実行"), ("extract_only", "2: 合格者抽出のみ")]:
            btn = tk.Button(
                tf_btn_grp,
                text=m_lbl,
                font=("Meiryo", 8, "bold"),
                padx=8,
                pady=2,
                relief=tk.FLAT,
                cursor="hand2",
                command=lambda mv=m_val: self._set_target_filter_mode_from_gui(mv),
            )
            btn.pack(side=tk.LEFT, padx=1)
            self._tf_mode_buttons[m_val] = btn

        ttk.Button(
            tf_top,
            text="✏️ 条件・NGワード編集",
            command=self._open_target_filter_editor,
        ).pack(side=tk.LEFT, padx=4)

        self._lbl_tf_summary = tk.Label(
            tf_panel,
            text="選別状態: 読込中...",
            font=("Meiryo", 8),
            bg="#EFF6FF",
            fg="#1E293B",
            anchor="w",
        )
        self._lbl_tf_summary.pack(fill=tk.X, pady=(4, 0))

        self.txt_messages = scrolledtext.ScrolledText(frame_msg, wrap=tk.WORD, font=("Meiryo", 9))
        self.txt_messages.pack(fill=tk.BOTH, expand=True)

    def _open_db_folder(self):
        db_dir = get_db_dir(self.base_dir)
        os.makedirs(db_dir, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(db_dir)
        else:
            subprocess.run(["xdg-open", db_dir])

    def _open_log_folder(self):
        log_dir = get_log_dir(self.base_dir)
        os.makedirs(log_dir, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(log_dir)
        else:
            subprocess.run(["xdg-open", log_dir])

    def _open_screenshot_folder(self):
        ss_dir = get_screenshot_dir(self.base_dir)
        os.makedirs(ss_dir, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(ss_dir)
        else:
            subprocess.run(["xdg-open", ss_dir])

    def _build_db_tab(self):
        top_bar = tk.Frame(self.tab_db, padx=8, pady=6)
        top_bar.pack(fill=tk.X)

        tk.Label(top_bar, text="💾 送信履歴 (dbフォルダ/アカウント名.DB)", font=("Meiryo", 9, "bold")).pack(side=tk.LEFT)
        
        tk.Label(top_bar, text="表示DB:", font=("Meiryo", 9)).pack(side=tk.LEFT, padx=(10, 2))
        self.cmb_db_account = ttk.Combobox(top_bar, state="readonly", width=20)
        self.cmb_db_account.pack(side=tk.LEFT, padx=2)
        self.cmb_db_account.bind("<<ComboboxSelected>>", lambda e: self._reload_db())

        tk.Label(top_bar, text="アクション:", font=("Meiryo", 9)).pack(side=tk.LEFT, padx=(8, 2))
        self.cmb_db_action = ttk.Combobox(
            top_bar,
            state="readonly",
            width=20,
            values=[
                "すべて",
                "DM (ユーザー単位)",
                "フォロー (ユーザー単位)",
                "リプライ (URL単位)",
                "引用RT (URL単位)",
                "いいね (URL単位)",
            ],
        )
        self.cmb_db_action.set("すべて")
        self.cmb_db_action.pack(side=tk.LEFT, padx=2)
        self.cmb_db_action.bind("<<ComboboxSelected>>", lambda e: self._reload_db())

        ttk.Button(top_bar, text="🔄 再読込", command=self._reload_db).pack(side=tk.LEFT, padx=3)
        ttk.Button(top_bar, text="📁 dbフォルダを開く", command=self._open_db_folder).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="📁 logフォルダを開く", command=self._open_log_folder).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="📸 スクショフォルダを開く", command=self._open_screenshot_folder).pack(side=tk.RIGHT, padx=3)
        ttk.Button(top_bar, text="🗑️ 選択履歴を削除", command=self._delete_selected_db).pack(side=tk.RIGHT, padx=3)

        cols_db = ("ID", "アクション", "ターゲット", "判定キー (ユーザー / 取得URL)", "使用アカウント", "ステータス", "送信日時", "文面抜粋")
        self.tree_db = ttk.Treeview(self.tab_db, columns=cols_db, show="headings")
        for c in cols_db:
            self.tree_db.heading(c, text=c)
            self.tree_db.column(c, width=90, anchor=tk.CENTER)
        self.tree_db.column("ID", width=45)
        self.tree_db.column("アクション", width=80)
        self.tree_db.column("ターゲット", width=120, anchor=tk.W)
        self.tree_db.column("判定キー (ユーザー / 取得URL)", width=250, anchor=tk.W)
        self.tree_db.column("文面抜粋", width=220, anchor=tk.W)

        self._db_row_meta = {}
        self.tree_db.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

    def _build_tools_tab(self):
        box = tk.LabelFrame(self.tab_tools, text=" 🛠️ システム診断 ＆ Python不要配布EXE作成 ", font=("Meiryo", 9, "bold"), padx=14, pady=12)
        box.pack(fill=tk.X, padx=14, pady=12)

        lbl = tk.Label(box, text="本ツールを他のPCに配布したい場合、ここで「単一EXEパッケージ」を作成できます。\nビルド完了後は Python 未インストールの Windows PC でもダブルクリックだけで動作します。", font=("Meiryo", 9), justify=tk.LEFT)
        lbl.pack(anchor="w", pady=4)

        btn_build = tk.Button(box, text="🔨 Python不要の単一EXE (x_auto_dm_gui.exe) を作成", font=("Meiryo", 10, "bold"), bg="#8B5CF6", fg="white", padx=16, pady=8, relief=tk.FLAT, cursor="hand2", command=self._start_build_process)
        btn_build.pack(anchor="w", pady=8)

    # ==========================
    # 設定ファイル自動全読み込み
    # ==========================
    def reload_all_configs(self):
        if not openpyxl:
            self.log("⚠️ openpyxl がインストールされていません。「初回セットアップ実行」を行ってください。")
            return

        try:
            self.config_mgr.repair_all_excel_styles_if_needed()
        except Exception:
            pass

        acc_path = os.path.join(self.base_dir, "アカウント情報.xlsx")
        name_path = os.path.join(self.base_dir, "アカウント名.xlsx")

        # 1. アカウント情報.xlsx 読込
        self.accounts_data = []
        if os.path.exists(acc_path):
            try:
                wb = openpyxl.load_workbook(acc_path, data_only=True)
                sheet = wb["アカウント設定"] if "アカウント設定" in wb.sheetnames else wb.active
                rows = list(sheet.iter_rows(values_only=True))
                if rows and len(rows) > 1:
                    headers = [str(h).strip() if h else f"col_{i}" for i, h in enumerate(rows[0])]
                    for r in rows[1:]:
                        if any(r):
                            d = dict(zip(headers, r))
                            has_acc = any(
                                k and d[k] is not None and str(d[k]).strip() != "" and
                                any(m in str(k).replace(" ", "").replace("　", "").replace("_", "").lower() for m in ["アカウントid", "アカウント名", "ユーザー名", "アカウント", "id"])
                                for k in d
                            )
                            if has_acc:
                                self.accounts_data.append(d)
                wb.close()
            except Exception as e:
                self.log(f"⚠️ アカウント情報.xlsx 読込エラー: {e}")

        # テーブル更新
        health_mgr = AccountHealthManager(self.base_dir) if AccountHealthManager is not None else None
        rec_state = load_runtime_recovery_state(self.base_dir) if load_runtime_recovery_state is not None else {}
        rec_ready_map = (rec_state.get("account_ready_times") or {}) if isinstance(rec_state, dict) else {}
        now_ui_ts = time.time()
        for item in self.tree_acc.get_children():
            self.tree_acc.delete(item)
        for acc in self.accounts_data:
            acc_id_str = str(acc.get("アカウントID", "") or acc.get("アカウント名", "") or acc.get("ユーザー名", "")).strip()
            clean_acc = normalize_screen_name(acc_id_str)
            prof_dir = os.path.join(self.base_dir, "browser_profiles", sanitize_filename(clean_acc)) if clean_acc else ""
            has_profile = bool(prof_dir and os.path.isdir(prof_dir))
            
            pw_val = str(acc.get("アカウントPW", "") or acc.get("パスワード", "") or acc.get("password", "") or "").strip()
            pw_display = "設定済 (●●●●)" if pw_val else "未入力 (Profile連携)"

            has_rebind_flag = bool(prof_dir and os.path.isfile(os.path.join(prof_dir, ".portable_needs_rebind")))
            has_portable_json = bool(prof_dir and os.path.isfile(os.path.join(prof_dir, "portable_session.json")))

            if has_rebind_flag and has_portable_json:
                has_token = "🔄 移行再バインド待機"
            elif has_profile and has_portable_json:
                has_token = "✅ profile連携済(移行可)"
            elif has_profile:
                has_token = "✅ profile連携済"
            elif acc.get("auth_token"):
                has_token = "設定済 (Cookie)"
            elif pw_val:
                has_token = "設定済 (PW)"
            else:
                has_token = "👤 profile連携 (推奨)"

            # アカウント専用Excel (例: wqwq1320.xlsx) から個別動作設定 (動作設定シート・全体動作パラメータ) を読込
            try:
                acc_target_path = self.config_mgr.get_target_path_for_account(clean_acc)
                acc_set = self.config_mgr.load_account_settings(clean_acc, target_path_override=acc_target_path, fallback_acc=acc)
            except Exception:
                acc_target_path = ""
                acc_set = {}

            passcode_val = str(acc_set.get("dm_passcode", "") or "").strip()
            if not passcode_val:
                for k, v in acc.items():
                    if k and v is not None and str(v).strip():
                        k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                        if any(m in k_clean for m in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "pin", "2fa"]):
                            raw = str(v).strip()
                            passcode_val = raw[:-2] if raw.endswith(".0") and raw[:-2].isdigit() else raw
                            break

            # 保存済みJSONからも確認（初回入力で記憶された値）
            if not passcode_val:
                try:
                    from db_manager import get_saved_passcodes
                    acc_clean = normalize_screen_name(str(acc.get("アカウントID", "") or acc.get("アカウント名", "")).strip())
                    saved_dict = get_saved_passcodes(self.base_dir)
                    passcode_val = saved_dict.get(acc_clean, "") or saved_dict.get(str(acc.get("アカウントID", "") or acc.get("アカウント名", "")).strip(), "")
                except Exception:
                    pass

            passcode_display = f"登録済 ({passcode_val})" if passcode_val else "未設定 (初回時に自動保存)"

            excel_name = os.path.basename(acc_target_path) if acc_target_path and os.path.exists(acc_target_path) else "アカウント名.xlsx"
            active_hours_val = str(acc_set.get("active_hours", "") or acc.get("稼働時間帯", "") or acc.get("稼働時間", "") or "").strip()
            active_hours_disp = active_hours_val or "24時間"

            status_disp = "✅ 稼働可能"
            if health_mgr is not None and clean_acc:
                try:
                    is_p, p_info = health_mgr.is_paused(clean_acc)
                    if is_p:
                        rem_m = max(1, int((float(p_info.get("paused_until") or 0) - now_ui_ts) // 60) + 1)
                        status_disp = f"⛔ 休止 ({rem_m}分)"
                    else:
                        ok_hr, _ = is_within_active_hours(active_hours_val)
                        if not ok_hr:
                            status_disp = "🌙 時間外"
                        else:
                            wait_until = float(rec_ready_map.get(clean_acc) or 0.0)
                            if wait_until > now_ui_ts:
                                rem_s = int(round(wait_until - now_ui_ts))
                                status_disp = f"⏳ 待機残 {rem_s}s"
                except Exception:
                    pass
            if status_disp == "✅ 稼働可能" and DatabaseManager is not None and clean_acc:
                try:
                    adb_path = get_account_db_path(self.base_dir, clean_acc)
                    if os.path.exists(adb_path):
                        pend_d_cnt = len(DatabaseManager(adb_path).fetch_pending_auto_delete_summary(limit=50))
                        if pend_d_cnt > 0:
                            status_disp = f"🧹 削除待 {pend_d_cnt}件"
                except Exception:
                    pass

            acts = acc_set.get("actions", {})
            enabled_modes = []
            for a_k, a_lbl in [("dm", "DM"), ("like", "いいね"), ("follow", "フォロー"), ("reply", "リプライ"), ("quote", "引用"), ("reply_ai", "リプライAI"), ("quote_ai", "引用AI")]:
                a_info = acts.get(a_k, {})
                if a_info.get("enabled") and a_info.get("mode"):
                    enabled_modes.append(f"{a_lbl}:{a_info.get('mode')}")
            target_mode_display = " / ".join(enabled_modes) if enabled_modes else (acc_set.get("target_mode") or "アクション別設定")
            t_cnt = acc_set.get("target_count", 15)

            is_dm = "ON" if acts.get("dm", {}).get("enabled") else "OFF"
            is_like = "ON" if (acts.get("like", {}).get("enabled") or any(acts.get(k, {}).get("like_enabled") for k in ["dm", "reply", "quote", "reply_ai", "quote_ai"] if acts.get(k, {}).get("enabled"))) else "OFF"
            is_follow = "ON" if (acts.get("follow", {}).get("enabled") or any(acts.get(k, {}).get("follow_enabled") for k in ["dm", "reply", "quote", "reply_ai", "quote_ai"] if acts.get(k, {}).get("enabled"))) else "OFF"
            is_reply = "ON" if acts.get("reply", {}).get("enabled") or acts.get("reply_ai", {}).get("enabled") else "OFF"
            is_quote = "ON" if acts.get("quote", {}).get("enabled") or acts.get("quote_ai", {}).get("enabled") else "OFF"

            self.tree_acc.insert("", tk.END, values=(
                acc.get("アカウント名", "") or acc.get("アカウントID", ""),
                pw_display,
                has_token,
                passcode_display,
                excel_name,
                active_hours_disp,
                status_disp,
                target_mode_display,
                f"{t_cnt}件",
                is_dm,
                is_like,
                is_follow,
                is_reply,
                is_quote,
            ))

        # 2. アカウント情報に登録されているアカウント名 (例: wqwq1320.xlsx) を最優先探索 & 自動複製
        primary_aid = ""
        for acc in self.accounts_data:
            aid = normalize_screen_name(str(acc.get("アカウントID", "") or acc.get("アカウント名", "") or acc.get("ユーザー名", "")).strip())
            if not aid:
                for k, v in acc.items():
                    if k and v and any(m in str(k).replace(" ", "").replace("　", "").replace("_", "").lower() for m in ["アカウントid", "アカウント名", "ユーザー名", "アカウント", "id"]):
                        aid = normalize_screen_name(str(v).strip())
                        if aid: break
            if aid:
                primary_aid = aid
                break

        template_xlsx = os.path.join(self.base_dir, "アカウント名.xlsx")
        if not os.path.exists(template_xlsx):
            template_xlsx = os.path.join(self.base_dir, "アカウント名情報.xlsx")

        # もしアカウント専用Excel ({primary_aid}.xlsx) が存在せず、テンプレート (アカウント名.xlsx) が存在する場合は自動複製
        if primary_aid and primary_aid != "アカウント名":
            primary_path = os.path.join(self.base_dir, f"{primary_aid}.xlsx")
            if not os.path.exists(primary_path) and os.path.exists(template_xlsx):
                try:
                    import shutil
                    shutil.copy2(template_xlsx, primary_path)
                except Exception:
                    pass

        target_name_candidates = []
        if primary_aid:
            target_name_candidates.extend([
                os.path.join(self.base_dir, f"{primary_aid}.xlsx"),
                os.path.join(self.base_dir, f"@{primary_aid}.xlsx"),
                os.path.join(self.base_dir, f"アカウント名_{primary_aid}.xlsx"),
                os.path.join(self.base_dir, f"アカウント_{primary_aid}.xlsx"),
            ])
        for acc in self.accounts_data:
            aid = normalize_screen_name(str(acc.get("アカウントID", "") or acc.get("アカウント名", "") or acc.get("ユーザー名", "")).strip())
            if aid:
                target_name_candidates.extend([
                    os.path.join(self.base_dir, f"{aid}.xlsx"),
                    os.path.join(self.base_dir, f"@{aid}.xlsx"),
                    os.path.join(self.base_dir, f"アカウント名_{aid}.xlsx"),
                    os.path.join(self.base_dir, f"アカウント_{aid}.xlsx"),
                ])
        # フォルダ内スキャン (大文字小文字・全角半角無視マッチ)
        if os.path.exists(self.base_dir):
            try:
                for fname in os.listdir(self.base_dir):
                    if fname.lower().endswith(".xlsx") and not fname.startswith("~$") and fname != "アカウント情報.xlsx":
                        stem = os.path.splitext(fname)[0].lstrip("@").strip().lower()
                        for acc in self.accounts_data:
                            aid = normalize_screen_name(str(acc.get("アカウントID", "") or acc.get("アカウント名", "") or "")).lower()
                            if aid and stem == aid:
                                target_name_candidates.insert(0, os.path.join(self.base_dir, fname))
            except Exception:
                pass

        target_name_candidates.extend([
            os.path.join(self.base_dir, "アカウント名.xlsx"),
            os.path.join(self.base_dir, "アカウント名情報.xlsx"),
            os.path.join(self.base_dir, "ターゲット.xlsx"),
            os.path.join(self.base_dir, "ターゲットリスト.xlsx"),
        ])

        name_path = os.path.join(self.base_dir, "アカウント名.xlsx")
        for cand in target_name_candidates:
            if cand and os.path.exists(cand):
                name_path = cand
                break

        self.current_target_file = name_path
        self.current_target_file_name = os.path.basename(name_path)
        if hasattr(self, "btn_name"):
            self.btn_name.config(text=f"📘 {self.current_target_file_name}", command=lambda: self._open_file(self.current_target_file_name))

        self.keywords_data = []
        self.reply_urls_data = []
        self.follow_urls_data = []
        self.dm_templates = []
        self.reply_templates = []
        self.quote_templates = []
        self.dm_ai_prompt_config = {}
        self.ai_prompt_config = {}
        self.quote_ai_prompt_config = {}

        if os.path.exists(name_path):
            try:
                wb = openpyxl.load_workbook(name_path, data_only=True)

                unified_groups = [
                    ("DM", ["DM", "DM_リスト", "DMリスト"]),
                    ("リプライ", ["リプライ", "リプ", "リプライ_リスト", "リプライリスト", "リプ_リスト", "リプリスト"]),
                    ("引用RT", ["引用リツイート", "引用RT", "引用RT_リスト", "引用RTリスト", "引用リツイート_リスト", "引用リツイートリスト"]),
                ]
                has_plan2_lists = any(
                    sn in wb.sheetnames and self.config_mgr._is_plan1_or_plan2_list_sheet(wb[sn])
                    for _, cands in unified_groups
                    for sn in cands
                )
                if has_plan2_lists:
                    for cmd_lbl, p2_cands in unified_groups:
                        hit_s = next(
                            (
                                wb[sn]
                                for sn in p2_cands
                                if sn in wb.sheetnames and self.config_mgr._is_plan1_or_plan2_list_sheet(wb[sn])
                            ),
                            None,
                        )
                        if hit_s is None:
                            continue
                        hdr_idx, cols, raw_rows = self.config_mgr._detect_plan2_list_sheet_columns(hit_s)
                        start_i = (hdr_idx + 1) if hdr_idx >= 0 else 4
                        kw_col = cols["kw"] if cols["kw"] is not None else 0
                        kt_col = cols["kw_type"] if cols["kw_type"] is not None else 1
                        rep_col = cols["reply_url"] if cols["reply_url"] is not None else 2
                        fol_col = cols["follow_url"] if cols["follow_url"] is not None else 3
                        note_col = cols["note"] if cols["note"] is not None else 6
                        for row in raw_rows[start_i:]:
                            if not row:
                                continue
                            note_s = str(row[note_col]).strip() if len(row) > note_col and row[note_col] else ""
                            if len(row) > kw_col and row[kw_col]:
                                kw_s = str(row[kw_col]).strip()
                                if kw_s and not kw_s.startswith(("【", "※")) and kw_s not in ("検索キーワード", "キーワード"):
                                    kt_s = str(row[kt_col]).strip() if len(row) > kt_col and row[kt_col] else "最新"
                                    self.keywords_data.append({"cmd": cmd_lbl, "keyword": kw_s, "type": kt_s})
                            if len(row) > rep_col and row[rep_col]:
                                rurl_s = str(row[rep_col]).strip()
                                if rurl_s and not rurl_s.startswith(("【", "※")) and rurl_s not in ("リプURL", "リプライURL"):
                                    self.reply_urls_data.append({"cmd": cmd_lbl, "url": rurl_s, "note": note_s})
                            if len(row) > fol_col and row[fol_col]:
                                furl_s = str(row[fol_col]).strip()
                                if furl_s and not furl_s.startswith(("【", "※")) and furl_s not in ("フォローURL",):
                                    self.follow_urls_data.append({"cmd": cmd_lbl, "url": furl_s, "note": note_s})
                else:
                    # 検索キーワード (命令別シート優先、無ければ旧共通シート)
                    has_split_kw = any(
                        f"{prefix}{sfx}" in wb.sheetnames
                        for prefix in ("検索_", "検索キーワード_")
                        for sfx in ("DM", "リプライ", "リプ", "引用RT", "引用リツイート")
                    )
                    if has_split_kw:
                        for cmd_lbl, sname_cands in [
                            ("DM", ["検索_DM", "検索キーワード_DM"]),
                            ("リプライ", ["検索_リプライ", "検索_リプ", "検索キーワード_リプライ"]),
                            ("引用RT", ["検索_引用RT", "検索_引用リツイート", "検索キーワード_引用RT", "検索キーワード_引用リツイート"]),
                        ]:
                            for sname in sname_cands:
                                if sname in wb.sheetnames:
                                    for r in wb[sname].iter_rows(min_row=2, values_only=True):
                                        if r and r[0]:
                                            self.keywords_data.append({"cmd": cmd_lbl, "keyword": str(r[0]), "type": str(r[1]) if len(r) > 1 and r[1] else "最新"})
                                    break
                    elif "検索キーワード" in wb.sheetnames:
                        for r in wb["検索キーワード"].iter_rows(min_row=2, values_only=True):
                            if r and r[0]:
                                self.keywords_data.append({"cmd": "共通", "keyword": str(r[0]), "type": str(r[1]) if len(r) > 1 and r[1] else "最新"})

                    # URLリスト_リプライ (命令別シート優先、無ければ旧共通シート)
                    has_split_rep = any(
                        f"{prefix}{sfx}" in wb.sheetnames
                        for prefix in ("リプURL_", "リプライURL_", "URLリスト_リプライ_")
                        for sfx in ("DM", "リプライ", "リプ", "引用RT", "引用リツイート")
                    )
                    if has_split_rep:
                        for cmd_lbl, sname_cands in [
                            ("DM", ["リプURL_DM", "リプライURL_DM", "URLリスト_リプライ_DM"]),
                            ("リプライ", ["リプURL_リプライ", "リプURL_リプ", "リプライURL_リプライ", "URLリスト_リプライ_リプライ"]),
                            ("引用RT", ["リプURL_引用RT", "リプURL_引用リツイート", "リプライURL_引用RT", "URLリスト_リプライ_引用RT", "URLリスト_リプライ_引用リツイート"]),
                        ]:
                            for sname in sname_cands:
                                if sname in wb.sheetnames:
                                    for r in wb[sname].iter_rows(min_row=2, values_only=True):
                                        if r and r[0]:
                                            self.reply_urls_data.append({"cmd": cmd_lbl, "url": str(r[0]), "note": str(r[1]) if len(r) > 1 and r[1] else ""})
                                    break
                    elif "URLリスト_リプライ" in wb.sheetnames:
                        for r in wb["URLリスト_リプライ"].iter_rows(min_row=2, values_only=True):
                            if r and r[0]:
                                self.reply_urls_data.append({"cmd": "共通", "url": str(r[0]), "note": str(r[1]) if len(r) > 1 and r[1] else ""})

                    # URLリスト_フォロー (命令別シート優先、無ければ旧共通シート)
                    has_split_fol = any(
                        f"{prefix}{sfx}" in wb.sheetnames
                        for prefix in ("フォローURL_", "URLリスト_フォロー_")
                        for sfx in ("DM", "リプライ", "リプ", "引用RT", "引用リツイート")
                    )
                    if has_split_fol:
                        for cmd_lbl, sname_cands in [
                            ("DM", ["フォローURL_DM", "URLリスト_フォロー_DM"]),
                            ("リプライ", ["フォローURL_リプライ", "フォローURL_リプ", "URLリスト_フォロー_リプライ"]),
                            ("引用RT", ["フォローURL_引用RT", "フォローURL_引用リツイート", "URLリスト_フォロー_引用RT", "URLリスト_フォロー_引用リツイート"]),
                        ]:
                            for sname in sname_cands:
                                if sname in wb.sheetnames:
                                    for r in wb[sname].iter_rows(min_row=2, values_only=True):
                                        if r and r[0]:
                                            self.follow_urls_data.append({"cmd": cmd_lbl, "url": str(r[0]), "note": str(r[1]) if len(r) > 1 and r[1] else ""})
                                    break
                    elif "URLリスト_フォロー" in wb.sheetnames:
                        for r in wb["URLリスト_フォロー"].iter_rows(min_row=2, values_only=True):
                            if r and r[0]:
                                self.follow_urls_data.append({"cmd": "共通", "url": str(r[0]), "note": str(r[1]) if len(r) > 1 and r[1] else ""})

                wb.close()
            except Exception as e:
                self.log(f"⚠️ アカウント名.xlsx 読込エラー: {e}")

            try:
                self.dm_fixed_text_config = self.config_mgr.load_fixed_text_settings(target_path_override=name_path, action_type="dm")
                self.reply_fixed_text_config = self.config_mgr.load_fixed_text_settings(target_path_override=name_path, action_type="reply")
                self.quote_fixed_text_config = self.config_mgr.load_fixed_text_settings(target_path_override=name_path, action_type="quote")
                self.dm_templates = list(self.dm_fixed_text_config.get("fixed_texts") or []) or self.config_mgr.load_dm_templates(target_path_override=name_path)
                self.reply_templates = list(self.reply_fixed_text_config.get("fixed_texts") or []) or self.config_mgr.load_reply_templates(target_path_override=name_path)
                self.quote_templates = list(self.quote_fixed_text_config.get("fixed_texts") or []) or self.config_mgr.load_quote_templates(target_path_override=name_path)
            except Exception:
                self.dm_fixed_text_config = {"fixed_text_mode": "off", "fixed_texts": []}
                self.reply_fixed_text_config = {"fixed_text_mode": "off", "fixed_texts": []}
                self.quote_fixed_text_config = {"fixed_text_mode": "off", "fixed_texts": []}

            try:
                self.dm_ai_prompt_config = self.config_mgr.load_ai_prompt_config(target_path_override=name_path, action_type="dm")
                self.ai_prompt_config = self.config_mgr.load_ai_prompt_config(target_path_override=name_path, action_type="reply")
                self.quote_ai_prompt_config = self.config_mgr.load_ai_prompt_config(target_path_override=name_path, action_type="quote")
            except Exception:
                self.dm_ai_prompt_config = {}
                self.ai_prompt_config = {}
                self.quote_ai_prompt_config = {}

        # サブテーブル反映
        for item in self.tree_kw.get_children():
            self.tree_kw.delete(item)
        for kw in self.keywords_data:
            self.tree_kw.insert("", tk.END, values=(kw.get("cmd", "共通"), kw["keyword"], kw["type"]))

        for item in self.tree_urls.get_children():
            self.tree_urls.delete(item)
        for u in self.reply_urls_data:
            if isinstance(u, dict):
                self.tree_urls.insert("", tk.END, values=(u.get("cmd", "共通"), "リプライURL", u["url"], u.get("note", "")))
            else:
                self.tree_urls.insert("", tk.END, values=("共通", "リプライURL", u, ""))
        for u in self.follow_urls_data:
            if isinstance(u, dict):
                self.tree_urls.insert("", tk.END, values=(u.get("cmd", "共通"), "フォローURL", u["url"], u.get("note", "")))
            else:
                self.tree_urls.insert("", tk.END, values=("共通", "フォローURL", u, ""))

        # 文面＆AIプロンプトテキスト表示
        try:
            preview_acc_set = self.config_mgr.load_account_settings("", target_path_override=name_path)
        except Exception:
            preview_acc_set = {}
        p_eng = preview_acc_set.get("ai_engine", "gemini")
        p_mod = str(preview_acc_set.get("ai_model", "") or "").strip()
        p_fb = str(preview_acc_set.get("ai_fallback_models", "") or "").strip()
        self.current_target_filter_cfg = preview_acc_set.get("target_filter") or _default_target_filter_settings()
        tf_m = normalize_target_filter_mode(self.current_target_filter_cfg.get("mode", "off"))
        tf_lbl_map = {"off": "0=OFF", "filter_and_run": "1=判定して実行", "extract_only": "2=合格者抽出のみ"}
        tf_ng_cnt = len(parse_ng_words_list(self.current_target_filter_cfg.get("ng_words", "")))
        self.txt_messages.delete("1.0", tk.END)
        self.txt_messages.insert(tk.END, f"=== 🤖 AIプロンプト ({self.current_target_file_name}) ===\n")
        self.txt_messages.insert(tk.END, f"AIエンジン: {p_eng} | 固定モデル: {p_mod or '(空欄: 既定自動)'} | 自動切替: {p_fb or '自動'}\n")
        self.txt_messages.insert(
            tk.END,
            f"🎯 ターゲット自動選別: {tf_lbl_map.get(tf_m, tf_m)} | NGワード: {tf_ng_cnt}個 | プロフ+直近10件: {'ON' if self.current_target_filter_cfg.get('fetch_profile_and_posts', True) else 'OFF'} | 誤爆防止(テンプレ非送信): {'ON' if self.current_target_filter_cfg.get('strict_no_fallback', True) else 'OFF'}\n"
            f"   ・狙いたい条件: {self.current_target_filter_cfg.get('target_condition', '')}\n"
            f"   ・除外したい条件: {self.current_target_filter_cfg.get('exclude_condition', '')}\n\n"
        )

        def _render_gui_prompt_block(title: str, cfg: dict, mode_kind: str):
            self.txt_messages.insert(tk.END, f"--- {title} ---\n")
            p_lbl = "DMの目的" if mode_kind == "dm" else ("引用リツイートの目的" if mode_kind == "quote" else "リプライの目的")
            tc_lbl = "ターゲット・送信対象の選定基準" if mode_kind == "dm" else ("ターゲット・引用対象の選定基準" if mode_kind == "quote" else "ターゲット・返信対象の選定基準")
            i_lbl = "対象者の状況・心理分析" if mode_kind == "dm" else ("引用元の分析・意図の把握" if mode_kind == "quote" else "対象者の投稿内容・意図の分析")
            s_lbl = "DM作成方針・自動選定" if mode_kind == "dm" else ("引用リツイート作成方針・自動選定" if mode_kind == "quote" else "リプライ作成方針・自動選定")
            ng_lbl = "NGルール・送信しない条件" if mode_kind == "dm" else "NGルール"

            intro_val = str(cfg.get('intro', '') or '').strip()
            pf_val = str(cfg.get('post_format', '') or '').strip()
            sr_val = str(cfg.get('selection_rule', '') or '').strip()
            ordered_items = [
                ("導入文", '（自動挿入）' if intro_val == '__AUTO__' else intro_val),
                ("あなたの役割", str(cfg.get('role', '') or '').strip()),
                ("キャラ設定・発信スタンス", str(cfg.get('character', '') or '').strip()),
                (p_lbl, str(cfg.get('purpose', '') or '').strip()),
                (tc_lbl, str(cfg.get('target_criteria', '') or '').strip()),
                ("アカウント知識DB・DB、情報の取り扱いルール", str(cfg.get('knowledge_db', '') or '').strip()),
                ("口調・文体ルール", str(cfg.get('tone_style', '') or '').strip()),
                ("対象の投稿情報", '（既定の投稿情報ブロックを自動挿入）' if pf_val == '__AUTO__' else pf_val),
                (i_lbl, str(cfg.get('instruction', '') or '').strip()),
                (s_lbl, '（既定の自動選定ルールを自動挿入）' if sr_val == '__AUTO__' else sr_val),
                ("CTA（行動喚起）", str(cfg.get('cta', '') or '').strip()),
                (ng_lbl, str(cfg.get('ng_rules', '') or '').strip()),
                ("出力ルール", str(cfg.get('output_rule', '') or '').strip()),
            ]
            active_blocks = [(lbl, val) for (lbl, val) in ordered_items if val]
            if active_blocks:
                rendered_blocks = [f"{idx}.【{lbl}】\n{val}" for idx, (lbl, val) in enumerate(active_blocks, start=1)]
                self.txt_messages.insert(tk.END, "\n\n\n\n".join(rendered_blocks) + "\n\n")
            else:
                self.txt_messages.insert(tk.END, "(全項目 未設定 / OFF)\n\n")

            ft_map_by_kind = {
                "dm": getattr(self, "dm_fixed_text_config", {}) or {},
                "reply": getattr(self, "reply_fixed_text_config", {}) or {},
                "quote": getattr(self, "quote_fixed_text_config", {}) or {},
            }
            ft_src = ft_map_by_kind.get(mode_kind, {}) or cfg
            ft_mode = str(ft_src.get('fixed_text_mode') or cfg.get('fixed_text_mode', 'off') or 'off').strip().lower()
            ft_mode_disp = '順番' if ft_mode == 'sequential' else ('ランダム' if ft_mode == 'random' else 'OFF')
            ft_items = [str(x).strip() for x in (ft_src.get('fixed_texts') or cfg.get('fixed_texts') or []) if str(x or '').strip()]
            self.txt_messages.insert(tk.END, f"【固定文章挿入 (リスト/固定文章シート設定)】\n{ft_mode_disp} / 登録数: {len(ft_items)}件\n\n")

        _render_gui_prompt_block("✉️ DM用プロンプト (DM)", self.dm_ai_prompt_config, "dm")
        _render_gui_prompt_block("💬 リプライ用プロンプト (リプライ)", self.ai_prompt_config, "reply")
        _render_gui_prompt_block("🔁 引用リツイート用プロンプト (引用リツイート)", self.quote_ai_prompt_config, "quote")
        self._refresh_fixed_text_buttons()
        self._refresh_target_filter_controls()
        self.txt_messages.insert(tk.END, "\n=== ✉️ DM固定文章 (DM) ===\n")
        for i, dm in enumerate(self.dm_templates, 1):
            self.txt_messages.insert(tk.END, f"[{i}] {dm}\n")
        self.txt_messages.insert(tk.END, "\n=== 💬 リプライ固定文章 (リプライ) ===\n")
        for i, rep in enumerate(self.reply_templates, 1):
            self.txt_messages.insert(tk.END, f"[{i}] {rep}\n")
        self.txt_messages.insert(tk.END, "\n=== 🔁 引用リツイート固定文章 (引用リツイート) ===\n")
        for i, q in enumerate(self.quote_templates, 1):
            self.txt_messages.insert(tk.END, f"[{i}] {q}\n")

        # 3. データベース履歴読込
        self._reload_db()

        # 4. 最上部サマリーラベル更新
        if self.accounts_data:
            first_acc = self.accounts_data[0]
            acc_id = first_acc.get("アカウントID", "") or first_acc.get("アカウント名", "未設定")
            clean_first = normalize_screen_name(str(acc_id))
            try:
                first_path = self.config_mgr.get_target_path_for_account(clean_first)
                first_set = self.config_mgr.load_account_settings(clean_first, target_path_override=first_path, fallback_acc=first_acc)
            except Exception:
                first_set = {}
            first_acts = first_set.get("actions", {})
            first_modes = [f"{k}:{v.get('mode')}" for k, v in first_acts.items() if v.get("enabled") and v.get("mode")]
            mode = " / ".join(first_modes) if first_modes else "アクション別モード設定"
            if len(mode) > 42:
                mode = mode[:42] + "..."
            try:
                from main import extract_target_interval_seconds, extract_account_interval_seconds
                tgt_min_s, tgt_max_s = extract_target_interval_seconds(first_acc, 60.0, 150.0)
                acc_min_s, acc_max_s = extract_account_interval_seconds(first_acc, 300.0, 900.0)
            except Exception:
                tgt_min_s, tgt_max_s = 60.0, 150.0
                acc_min_s, acc_max_s = 300.0, 900.0

            url_cnt = len(self.reply_urls_data) + len(self.follow_urls_data)
            msg_cnt = len(self.dm_templates) + len(self.reply_templates) + len(self.quote_templates)
            self.lbl_summary_acc.config(text=f"アカウント: @{acc_id}")
            self.lbl_summary_mode.config(text=f"モード: {mode}")
            self.lbl_summary_interval.config(text=f"実行間隔: {acc_min_s:.0f}〜{acc_max_s:.0f}s | 送信待機: {tgt_min_s:.0f}〜{tgt_max_s:.0f}s")
            self.lbl_summary_target.config(text=f"キーワード: {len(self.keywords_data)}件 | URL: {url_cnt}件 | 文面: {msg_cnt}件")
        else:
            self.lbl_summary_acc.config(text="アカウント: 未設定")

        # 窓数設定反映（GUI保存済み優先、未保存時はExcelの「窓数」シート）
        try:
            prefs_now = load_launcher_prefs(self.base_dir) if load_launcher_prefs is not None else {}
            if isinstance(prefs_now, dict) and prefs_now.get("max_concurrent_pinned"):
                p_conc = int(prefs_now.get("max_concurrent", 1) or 1)
                if hasattr(self, "var_concurrency") and 1 <= p_conc <= 20:
                    self.var_concurrency.set(1 if (hasattr(self, "var_low_spec") and self.var_low_spec.get()) else p_conc)
            else:
                excel_conc = self.config_mgr.load_max_concurrent()
                if hasattr(self, "var_concurrency") and 1 <= excel_conc <= 20:
                    self.var_concurrency.set(1 if (hasattr(self, "var_low_spec") and self.var_low_spec.get()) else excel_conc)
        except Exception:
            pass

        # 読込完了メッセージ (登録アカウントに応じたExcelファイル名を動的表示)
        if not hasattr(self, "_ready_logged_file") or self._ready_logged_file != self.current_target_file_name:
            self._ready_logged_file = self.current_target_file_name
            self.log(f"【準備完了】「アカウント情報.xlsx」「{self.current_target_file_name}」を読み込みました。")
            self.log("「本番自動実行を開始」または「1件のみ安全テスト」をクリックしてください。\n")

    def _refresh_fixed_text_buttons(self):
        if hasattr(self, "_lbl_ft_target_file"):
            fname = getattr(self, "current_target_file_name", "アカウント名.xlsx")
            self._lbl_ft_target_file.config(text=f"対象Excel: {fname} （固定文章挿入: OFF / 順番 / ランダム）")
        if not hasattr(self, "_ft_mode_buttons"):
            return
        cfg_map = {
            "dm": getattr(self, "dm_fixed_text_config", None) or getattr(self, "dm_ai_prompt_config", {}) or {},
            "reply": getattr(self, "reply_fixed_text_config", None) or getattr(self, "ai_prompt_config", {}) or {},
            "quote": getattr(self, "quote_fixed_text_config", None) or getattr(self, "quote_ai_prompt_config", {}) or {},
        }
        for kind_key, btn_map in self._ft_mode_buttons.items():
            cur_mode = str(cfg_map.get(kind_key, {}).get("fixed_text_mode", "off") or "off").strip().lower()
            if cur_mode not in ("off", "sequential", "random"):
                cur_mode = "off"
            for m_key, btn in btn_map.items():
                is_active = (m_key == cur_mode)
                if is_active:
                    bg = "#334155" if m_key == "off" else "#D97706"
                    fg = "#FFFFFF"
                else:
                    bg = "#F1F5F9"
                    fg = "#475569"
                btn.config(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)

    def _set_fixed_text_mode_from_gui(self, action_kind: str, mode_val: str):
        target_path = getattr(self, "current_target_file", "")
        if not target_path or not os.path.exists(target_path):
            messagebox.showwarning("ファイル未検出", "対象の設定Excelファイルが見つかりませんでした。", parent=self.root)
            return
        fixed_sheet_map = {
            "dm": ["DM", "DM_リスト", "DMリスト", "DM固定文章", "DM内容"],
            "reply": ["リプライ", "リプ", "リプライ_リスト", "リプライリスト", "リプ_リスト", "リプライ固定文章", "リプライ内容"],
            "quote": ["引用リツイート", "引用RT", "引用RT_リスト", "引用RTリスト", "引用リツイート_リスト", "引用リツイート固定文章", "引用RT固定文章", "引用リツイート内容", "引用RT内容"],
        }
        ai_sheet_map = {
            "dm": ["DM", "AIプロンプト_DM", "DM_設定"],
            "reply": ["リプライ", "AIプロンプト_リプライ", "リプライ_設定"],
            "quote": ["引用リツイート", "引用RT", "AIプロンプト_引用リツイート", "引用RT_設定"],
        }
        kind_label_map = {
            "dm": "DM用",
            "reply": "リプライ用",
            "quote": "引用リツイート用",
        }
        excel_val_map = {
            "off": "OFF",
            "sequential": "順番",
            "random": "ランダム",
        }
        excel_val = excel_val_map.get(mode_val, "OFF")
        try:
            wb = openpyxl.load_workbook(target_path)
            target_ws = None
            using_fixed_sheet = False
            bare_p1 = {"DM", "リプライ", "リプ", "引用リツイート", "引用RT"}
            for sname in fixed_sheet_map.get(action_kind, []):
                if sname in wb.sheetnames:
                    cand_ws = wb[sname]
                    if sname in bare_p1 and self.config_mgr._is_combined_action_sheet(cand_ws):
                        target_ws = cand_ws
                        using_fixed_sheet = True
                        break
                    elif sname not in bare_p1:
                        target_ws = cand_ws
                        using_fixed_sheet = True
                        break
            if target_ws is None:
                for ai_sname in ai_sheet_map.get(action_kind, ["リプライ", "AIプロンプト_リプライ", "リプライ_設定"]):
                    if ai_sname in wb.sheetnames:
                        cand_ws = wb[ai_sname]
                        if ai_sname in bare_p1 and not self.config_mgr._is_combined_action_sheet(cand_ws):
                            continue
                        target_ws = cand_ws
                        break
            if target_ws is None:
                for fallback_bare in fixed_sheet_map.get(action_kind, []):
                    if fallback_bare in wb.sheetnames:
                        target_ws = wb[fallback_bare]
                        using_fixed_sheet = True
                        break
            if target_ws is None:
                wb.close()
                messagebox.showwarning(
                    "シート未検出",
                    f"{os.path.basename(target_path)} にリスト/固定文章シートまたは設定シートが見つかりません。\nWeb画面から最新のExcelを出力してください。",
                    parent=self.root,
                )
                return

            target_row = None
            target_key_col = 1
            output_rule_row = None
            scan_max_col = min(max(target_ws.max_column, 14), 20)
            for r in range(1, target_ws.max_row + 1):
                for c_chk in range(1, scan_max_col + 1):
                    c_val = str(target_ws.cell(row=r, column=c_chk).value or "").strip()
                    c_clean = c_val.replace(" ", "").replace("　", "")
                    if c_clean in ("固定文章挿入", "固定文章モード", "固定文挿入", "固定文モード", "固定文章の挿入"):
                        target_row = r
                        target_key_col = c_chk
                        break
                    if c_chk == 1 and c_clean == "出力ルール":
                        output_rule_row = r
                if target_row is not None:
                    break
            if target_row is not None:
                target_ws.cell(row=target_row, column=target_key_col + 1, value=excel_val)
            elif using_fixed_sheet:
                if self.config_mgr._is_combined_action_sheet(target_ws):
                    target_ws.cell(row=2, column=13, value="固定文章挿入")
                    target_ws.cell(row=2, column=14, value=excel_val)
                    target_ws.cell(row=2, column=15, value="AI生成ON時=「順番/ランダム」でAI出力末尾に改行×2＋Q列固定文章を追加（OFFならAI出力のみ） / AI生成OFF時=Q列の固定文章から取得")
                else:
                    target_ws.insert_rows(2)
                    target_ws.cell(row=2, column=1, value="固定文章挿入")
                    target_ws.cell(row=2, column=2, value=excel_val)
                    target_ws.cell(row=2, column=3, value="AI生成ON時は出力末尾に「改行×2+固定文章」挿入 / AI生成OFF時はこのシートの文章をそのまま引用（OFF / 順番 / ランダム）")
            else:
                insert_r = (output_rule_row + 3) if output_rule_row else (target_ws.max_row + 3)
                target_ws.cell(row=insert_r, column=1, value="固定文章挿入")
                target_ws.cell(row=insert_r, column=2, value=excel_val)
                target_ws.cell(row=insert_r, column=3, value="AI生成ON時は出力末尾に「改行×2+固定文章」挿入 / OFF時は固定文章シートから引用（OFF / 順番 / ランダム）")
            try:
                from config_manager import normalize_workbook_styles
                normalize_workbook_styles(wb, repair_buffer_rows=True)
            except Exception:
                pass
            wb.save(target_path)
            wb.close()
            self.log(f"📌 【固定文章挿入 切替】 {os.path.basename(target_path)} [{kind_label_map.get(action_kind, action_kind)} / {target_ws.title}] → 「{excel_val}」に保存しました。", tag="SUCCESS")
            self.reload_all_configs()
        except PermissionError:
            messagebox.showerror(
                "Excel保存エラー",
                f"「{os.path.basename(target_path)}」がExcel等で開かれているため保存できませんでした。\nExcelを閉じてからもう一度ボタンを押してください。",
                parent=self.root,
            )
        except Exception as e:
            messagebox.showerror("保存エラー", f"固定文章モードの保存に失敗しました:\n{e}", parent=self.root)

    def _refresh_target_filter_controls(self):
        cfg = getattr(self, "current_target_filter_cfg", None) or _default_target_filter_settings()
        cur_mode = normalize_target_filter_mode(cfg.get("mode", "off"))
        if hasattr(self, "_tf_mode_buttons"):
            for m_val, btn in self._tf_mode_buttons.items():
                is_active = (m_val == cur_mode)
                if is_active:
                    bg = "#334155" if m_val == "off" else ("#0D9488" if m_val == "extract_only" else "#2563EB")
                    fg = "#FFFFFF"
                else:
                    bg = "#F1F5F9"
                    fg = "#475569"
                btn.config(bg=bg, fg=fg, activebackground=bg, activeforeground=fg)
        if hasattr(self, "_lbl_tf_summary"):
            ng_cnt = len(parse_ng_words_list(cfg.get("ng_words", "")))
            prof_lbl = "ON" if cfg.get("fetch_profile_and_posts", True) else "OFF"
            strict_lbl = "ON" if cfg.get("strict_no_fallback", True) else "OFF"
            tgt_snip = str(cfg.get("target_condition") or "").replace("\n", " ")[:36]
            if len(str(cfg.get("target_condition") or "")) > 36:
                tgt_snip += "..."
            self._lbl_tf_summary.config(
                text=f"狙い: 「{tgt_snip or '未設定'}」 | NGワード: {ng_cnt}個 | プロフ+直近10件: {prof_lbl} | 誤爆防止(テンプレ非送信): {strict_lbl}"
            )

    def _set_target_filter_mode_from_gui(self, mode_val: str):
        target_path = getattr(self, "current_target_file", "")
        if not target_path or not os.path.exists(target_path):
            messagebox.showwarning("ファイル未検出", "対象の設定Excelファイルが見つかりませんでした。", parent=self.root)
            return
        excel_val_map = {
            "off": "0=OFF",
            "filter_and_run": "1=判定して実行",
            "extract_only": "2=合格者抽出のみ",
        }
        norm_m = normalize_target_filter_mode(mode_val)
        excel_val = excel_val_map.get(norm_m, "0=OFF")
        try:
            ok = self.config_mgr.save_target_filter_settings(target_path, {"mode": excel_val})
            if not ok:
                messagebox.showerror(
                    "保存エラー",
                    f"「{os.path.basename(target_path)}」がExcel等で開かれているため保存できませんでした。\nExcelを閉じてからもう一度お試しください。",
                    parent=self.root,
                )
                return
            self.log(f"🎯 【ターゲット自動選別 切替】 {os.path.basename(target_path)} → 「{excel_val}」に保存しました。", tag="SUCCESS")
            self.reload_all_configs()
        except Exception as e:
            messagebox.showerror("保存エラー", f"ターゲット選別設定の保存に失敗しました:\n{e}", parent=self.root)

    def _open_target_filter_editor(self):
        target_path = getattr(self, "current_target_file", "")
        if not target_path or not os.path.exists(target_path):
            messagebox.showwarning("ファイル未検出", "対象の設定Excelファイルが見つかりませんでした。", parent=self.root)
            return
        cfg = dict(getattr(self, "current_target_filter_cfg", None) or _default_target_filter_settings())
        dlg = tk.Toplevel(self.root)
        dlg.title(f"🎯 ターゲット自動選別・AIフィルタ編集 ({os.path.basename(target_path)})")
        dlg.geometry("680x590")
        dlg.transient(self.root)
        dlg.grab_set()

        frm = tk.Frame(dlg, padx=14, pady=12)
        frm.pack(fill=tk.BOTH, expand=True)

        tk.Label(frm, text="反映先シート:", font=("Meiryo", 9, "bold")).pack(anchor="w")
        scope_var = tk.StringVar(value="")
        scope_row = tk.Frame(frm)
        scope_row.pack(fill=tk.X, pady=(2, 8))
        for sv, sl in [
            ("", "全シート共通 (DM・リプライ・引用リツイート / 旧設定)"),
            ("dm", "DMのみ"),
            ("reply", "リプライのみ"),
            ("quote", "引用リツイートのみ"),
        ]:
            ttk.Radiobutton(scope_row, text=sl, value=sv, variable=scope_var).pack(side=tk.LEFT, padx=(0, 8))

        tk.Label(frm, text="選別モード:", font=("Meiryo", 9, "bold")).pack(anchor="w")
        mode_var = tk.StringVar(value=normalize_target_filter_mode(cfg.get("mode", "off")))
        mode_row = tk.Frame(frm)
        mode_row.pack(fill=tk.X, pady=(2, 8))
        for mv, ml in [
            ("off", "0=OFF（選別なし）"),
            ("filter_and_run", "1=判定して実行（合格者のみ送信・反応）"),
            ("extract_only", "2=合格者抽出のみ（ターゲット履歴に未送信保存）"),
        ]:
            ttk.Radiobutton(mode_row, text=ml, value=mv, variable=mode_var).pack(anchor="w", pady=1)

        tk.Label(frm, text="狙いたい人（合格条件）:", font=("Meiryo", 9, "bold")).pack(anchor="w", pady=(4, 2))
        txt_tgt = scrolledtext.ScrolledText(frm, height=4, wrap=tk.WORD, font=("Meiryo", 9))
        txt_tgt.pack(fill=tk.X)
        txt_tgt.insert("1.0", str(cfg.get("target_condition") or ""))

        tk.Label(frm, text="除外したい人（NG条件）:", font=("Meiryo", 9, "bold")).pack(anchor="w", pady=(8, 2))
        txt_exc = scrolledtext.ScrolledText(frm, height=4, wrap=tk.WORD, font=("Meiryo", 9))
        txt_exc.pack(fill=tk.X)
        txt_exc.insert("1.0", str(cfg.get("exclude_condition") or ""))

        tk.Label(frm, text="即除外NGワード（カンマ区切り / 0秒無料ブロック）:", font=("Meiryo", 9, "bold")).pack(anchor="w", pady=(8, 2))
        txt_ng = scrolledtext.ScrolledText(frm, height=3, wrap=tk.WORD, font=("Meiryo", 9))
        txt_ng.pack(fill=tk.X)
        txt_ng.insert("1.0", str(cfg.get("ng_words") or ""))

        chk_row = tk.Frame(frm)
        chk_row.pack(fill=tk.X, pady=(10, 6))
        var_prof = tk.BooleanVar(value=bool(cfg.get("fetch_profile_and_posts", True)))
        var_strict = tk.BooleanVar(value=bool(cfg.get("strict_no_fallback", True)))
        ttk.Checkbutton(chk_row, text="プロフィール欄＋直近ポスト3件を取得してAI判定する（推奨）", variable=var_prof).pack(anchor="w")
        ttk.Checkbutton(chk_row, text="誤爆防止: AI失敗・判定不明時は定型テンプレート送信せず安全スキップ（推奨）", variable=var_strict).pack(anchor="w")

        btn_row = tk.Frame(frm)
        btn_row.pack(fill=tk.X, pady=(10, 0))

        def _on_save():
            excel_mode = {"off": "0=OFF", "filter_and_run": "1=判定して実行", "extract_only": "2=合格者抽出のみ"}.get(mode_var.get(), "0=OFF")
            patch = {
                "mode": excel_mode,
                "target_condition": txt_tgt.get("1.0", tk.END).strip(),
                "exclude_condition": txt_exc.get("1.0", tk.END).strip(),
                "ng_words": txt_ng.get("1.0", tk.END).strip(),
                "fetch_profile_and_posts": bool(var_prof.get()),
                "strict_no_fallback": bool(var_strict.get()),
            }
            chosen_scope = scope_var.get()
            ok = self.config_mgr.save_target_filter_settings(target_path, patch, action_type=chosen_scope)
            if not ok:
                messagebox.showerror(
                    "保存エラー",
                    f"「{os.path.basename(target_path)}」が開かれているため保存できませんでした。Excelを閉じてから再実行してください。",
                    parent=dlg,
                )
                return
            dlg.destroy()
            scope_lbl = chosen_scope.upper() if chosen_scope else "全シート"
            self.log(f"🎯 【ターゲット自動選別 条件更新】 {os.path.basename(target_path)} [{scope_lbl}] ({excel_mode}) を保存しました。", tag="SUCCESS")
            self.reload_all_configs()

        ttk.Button(btn_row, text="💾 Excelに保存", command=_on_save).pack(side=tk.RIGHT, padx=4)
        ttk.Button(btn_row, text="キャンセル", command=dlg.destroy).pack(side=tk.RIGHT, padx=4)

    def _reload_db(self):
        for item in self.tree_db.get_children():
            self.tree_db.delete(item)
        self._db_row_meta = {}

        # dbフォルダ内の全DB一覧を取得してコンボボックスを更新
        db_dir = get_db_dir(self.base_dir)
        db_files = []
        if os.path.exists(db_dir):
            for f in os.listdir(db_dir):
                if f.lower().endswith(".db"):
                    db_files.append(f)
        db_files.sort()

        root_db = "アカウント名.db"
        if os.path.exists(os.path.join(self.base_dir, root_db)) and root_db not in db_files:
            db_files.append(root_db)

        combo_values = ["全アカウント (統合表示)"] + db_files
        self.cmb_db_account["values"] = combo_values
        selected = self.cmb_db_account.get()
        if not selected or selected not in combo_values:
            selected = combo_values[0]
            self.cmb_db_account.set(selected)

        action_label = self.cmb_db_action.get() if hasattr(self, "cmb_db_action") else "すべて"
        action_filter_map = {
            "すべて": "ALL",
            "DM (ユーザー単位)": "DM",
            "フォロー (ユーザー単位)": "FOLLOW",
            "リプライ (URL単位)": "REPLY",
            "引用RT (URL単位)": "QUOTE",
            "いいね (URL単位)": "LIKE",
        }
        action_filter = action_filter_map.get(action_label, "ALL")

        # 読み込むDBファイルのリスト
        targets_to_read = []
        if selected == "全アカウント (統合表示)":
            for f in db_files:
                targets_to_read.append(os.path.join(db_dir, f) if f != root_db else os.path.join(self.base_dir, f))
        else:
            targets_to_read.append(os.path.join(db_dir, selected) if selected != root_db else os.path.join(self.base_dir, selected))

        all_rows = []
        for path in targets_to_read:
            if not os.path.exists(path):
                continue
            try:
                if DatabaseManager is not None:
                    mgr = DatabaseManager(path)
                    rows = mgr.fetch_history(action_filter=action_filter, limit=250)
                    all_rows.extend(rows)
                else:
                    conn = sqlite3.connect(path)
                    cursor = conn.cursor()
                    cursor.execute("SELECT id, target_screen_name, account_id_used, action_type, status, created_at, snippet FROM sent_history ORDER BY id DESC LIMIT 200")
                    for r in cursor.fetchall():
                        all_rows.append({
                            "id": r[0],
                            "target_key": r[1],
                            "target_screen_name": r[1],
                            "target_url": "",
                            "account_id_used": r[2],
                            "action_type": r[3],
                            "status": r[4],
                            "created_at": r[5],
                            "snippet": r[6],
                            "db_path": path,
                        })
                    conn.close()
            except Exception as e:
                self.log(f"⚠️ DB読込警告 ({os.path.basename(path)}): {e}")

        all_rows.sort(key=lambda x: (str(x.get("created_at", "")), int(x.get("id", 0))), reverse=True)
        for r in all_rows[:300]:
            act_disp = r.get("action_type", "")
            tgt_name = r.get("target_screen_name", "")
            tgt_disp = f"@{tgt_name.lstrip('@')}" if tgt_name else ""
            key_disp = r.get("target_url") or r.get("target_key") or tgt_disp
            if act_disp in ("DM", "FOLLOW"):
                key_disp = tgt_disp or r.get("target_key", "")
            iid = self.tree_db.insert("", tk.END, values=(
                r.get("id", ""),
                act_disp,
                tgt_disp,
                key_disp,
                r.get("account_id_used", ""),
                r.get("status", ""),
                r.get("created_at", ""),
                r.get("snippet", ""),
            ))
            self._db_row_meta[iid] = (r.get("db_path", ""), act_disp, r.get("id"))

    def _delete_selected_db(self):
        selected = self.tree_db.selection()
        if not selected:
            messagebox.showinfo("案内", "削除したい履歴を選択してください。")
            return
        iid = selected[0]
        meta = getattr(self, "_db_row_meta", {}).get(iid)
        vals = self.tree_db.item(iid)["values"]
        rec_id = vals[0]
        act_type = vals[1] if len(vals) > 1 else ""

        deleted = False
        if meta and meta[0] and DatabaseManager is not None:
            db_path, meta_act, meta_id = meta
            try:
                mgr = DatabaseManager(db_path)
                deleted = mgr.delete_record(meta_act, int(meta_id))
            except Exception:
                deleted = False
        else:
            db_dir = get_db_dir(self.base_dir)
            selected_file = self.cmb_db_account.get()
            if selected_file and selected_file != "全アカウント (統合表示)":
                targets_to_del = [os.path.join(db_dir, selected_file)]
            else:
                targets_to_del = [os.path.join(db_dir, f) for f in os.listdir(db_dir) if f.lower().endswith(".db")]
                if os.path.exists(os.path.join(self.base_dir, "アカウント名.db")):
                    targets_to_del.append(os.path.join(self.base_dir, "アカウント名.db"))
            for path in targets_to_del:
                try:
                    if DatabaseManager is not None and act_type:
                        if DatabaseManager(path).delete_record(act_type, int(rec_id)):
                            deleted = True
                            break
                except Exception:
                    pass

        if deleted:
            self._reload_db()
            self.log(f"🗑️ [{act_type}] 履歴ID {rec_id} を削除しました（再実行可能になりました）。")
        else:
            messagebox.showwarning("案内", "該当レコードが見つかりませんでした。")

    def _start_main_process(self):
        script = os.path.join(self.script_dir, "main.py")
        self._run_script_in_thread(script, "【本番自動実行】", is_main_auto=True, resume_mode=False)

    def _start_test_process(self):
        script = os.path.join(self.script_dir, "test_single.py")
        self._run_script_in_thread(script, "【単体テスト】")

    def _start_setup_process(self):
        if getattr(sys, 'frozen', False):
            messagebox.showinfo(
                "案内",
                "他PC配布用EXE版にはPython実行環境とChromiumブラウザがすでに同梱されているため、\n"
                "初回セットアップは不要です（そのままご利用いただけます）。"
            )
            return
        req_file = os.path.join(self.script_dir, "requirements.txt")
        if not os.path.exists(req_file):
            req_file = os.path.join(self.base_dir, "requirements.txt")
        py_exe = sys.executable
        if sys.platform == "win32" and py_exe.lower().endswith("pythonw.exe"):
            cand = os.path.join(os.path.dirname(py_exe), "python.exe")
            if os.path.isfile(cand):
                py_exe = cand
        self._run_command_in_thread([py_exe, "-m", "pip", "install", "-r", req_file], "【pip インストール】", next_cmd=[py_exe, "-m", "playwright", "install", "chromium"])

    def _start_build_dist_process(self):
        if getattr(sys, 'frozen', False):
            messagebox.showinfo(
                "案内",
                "このアプリはすでに配布用EXEとしてビルド済みです。\n"
                "このフォルダごと（またはZIP圧縮して）他のPCへコピーするだけでそのまま動作します。"
            )
            return
        script = os.path.join(self.script_dir, "build_dist_package.py")
        if not os.path.exists(script):
            script = os.path.join(self.base_dir, "build_dist_package.py")
        if not os.path.exists(script):
            messagebox.showinfo("案内", "build_dist_package.py が見つかりません（配布パッケージ内では実行不要です）。")
            return
        self._run_command_in_thread([sys.executable, script], "【他PC配布用パッケージ自動作成】")

    def _start_build_process(self):
        self._start_build_dist_process()

    def _cleanup_tool_browsers_for_recovery(self):
        """自動再起動前に本ツール専用の残留ブラウザプロセス・ロック・終了フラグを安全掃除（個人Chromeは保護）"""
        if sys.platform == "win32":
            try:
                ps_env = os.environ.copy()
                ps_env["X_CLEANUP_BASE"] = os.path.abspath(self.base_dir)
                ps_cmd = (
                    "$b = $env:X_CLEANUP_BASE; "
                    "if ($b) { "
                    "  $esc = [regex]::Escape($b); "
                    "  Get-CimInstance Win32_Process | Where-Object { "
                    "    ($_.Name -match 'chrome|msedge|chromium|chromedriver|playwright|node') -and "
                    "    $_.CommandLine -and ($_.CommandLine -match $esc) "
                    "  } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } "
                    "}"
                )
                subprocess.run(
                    ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
                    capture_output=True,
                    timeout=8,
                    env=ps_env,
                    creationflags=subprocess.CREATE_NO_WINDOW,
                )
            except Exception:
                pass

        try:
            from browser_controller import sanitize_chrome_profile_exit_state
        except Exception:
            sanitize_chrome_profile_exit_state = None

        profiles_root = os.path.join(self.base_dir, "browser_profiles")
        if os.path.isdir(profiles_root):
            try:
                for entry in os.listdir(profiles_root):
                    prof_dir = os.path.join(profiles_root, entry)
                    if not os.path.isdir(prof_dir):
                        continue
                    for lname in ("SingletonLock", "SingletonCookie", "SingletonSocket", "lockfile", ".active_session.lock"):
                        lp = os.path.join(prof_dir, lname)
                        if os.path.exists(lp):
                            try:
                                os.remove(lp)
                            except Exception:
                                pass
                    if sanitize_chrome_profile_exit_state is not None:
                        try:
                            sanitize_chrome_profile_exit_state(prof_dir)
                        except Exception:
                            pass
            except Exception:
                pass

    def _kill_process_tree_for_recovery(self, proc):
        """フリーズ検知時の安全強制終了（手動停止扱いにはせず、再開チェックポイントを保持したままブラウザ一式を終了）"""
        if proc:
            try:
                pid = proc.pid
                if sys.platform == "win32":
                    subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)], capture_output=True, timeout=6, creationflags=subprocess.CREATE_NO_WINDOW)
                else:
                    proc.terminate()
                    proc.kill()
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
        time.sleep(0.8)
        self._cleanup_tool_browsers_for_recovery()

    def _run_script_in_thread(self, script_path, label, is_main_auto: bool = False, resume_mode: bool = False):
        if self.running_process and not resume_mode:
            messagebox.showinfo("実行中", "すでにプロセスが実行中です。")
            return

        if not resume_mode:
            self._manual_stop_requested = False
            self._auto_recover_generation = getattr(self, "_auto_recover_generation", 0) + 1
            self._recovery_history = []
        my_gen = getattr(self, "_auto_recover_generation", 0)

        self._set_ui_running(True)
        if resume_mode:
            self.log(f"\n{'='*60}\n>>> 🔄 {label} を自動再起動し、前回の続きから再開します...\n{'='*60}", tag="INFO")
        else:
            self.log(f"\n{'='*60}\n>>> {label} を開始します...\n{'='*60}")

        def worker():
            will_auto_restart = False
            try:
                stop_file = os.path.join(self.base_dir, ".stop")
                pause_file = os.path.join(self.base_dir, ".pause")
                if os.path.exists(stop_file):
                    try:
                        os.remove(stop_file)
                    except Exception:
                        pass

                low_spec_enabled = bool(getattr(self, "var_low_spec", tk.BooleanVar(value=False)).get())
                show_browser = bool(getattr(self, "var_show_browser", tk.BooleanVar(value=True)).get())
                simultaneous_guard = bool(getattr(self, "var_simultaneous_guard", tk.BooleanVar(value=True)).get())
                stealth_env_guard = bool(getattr(self, "var_stealth_env_guard", tk.BooleanVar(value=True)).get())
                warmup_lbl = getattr(self, "var_warmup_label", tk.StringVar(value="起動時＋待機中 (推奨)")).get()
                warmup_code = getattr(self, "_warmup_label_to_code", {}).get(warmup_lbl, "always")
                env = os.environ.copy()
                env["PYTHONIOENCODING"] = "utf-8"
                env["PYTHONUTF8"] = "1"
                env["LAUNCHER_PID"] = str(os.getpid())
                env["X_AUTO_DM_BASE_DIR"] = self.base_dir
                env["TOOL_LOW_SPEC_MODE"] = "1" if low_spec_enabled else "0"
                env["TOOL_HEADLESS"] = "0" if show_browser else "1"
                env["TOOL_SIMULTANEOUS_GUARD"] = "1" if simultaneous_guard else "0"
                env["TOOL_STEALTH_ENV_GUARD"] = "1" if stealth_env_guard else "0"
                env["TOOL_STARTUP_WARMUP_MODE"] = warmup_code
                env["TOOL_MAX_CONCURRENT"] = "1" if low_spec_enabled else str(getattr(self, "var_concurrency", tk.IntVar(value=1)).get())
                env["TOOL_RESUMED_FROM_RECOVERY"] = "1" if resume_mode else "0"

                # 他PC実行（PyInstaller EXE化環境）自動判定
                if getattr(sys, 'frozen', False):
                    if "test_single.py" in script_path:
                        cmd = [sys.executable, "--cli-test"]
                    elif "edit_account.py" in script_path:
                        cmd = [sys.executable, "--cli-edit"]
                    elif "chrome_launcher.py" in script_path:
                        cmd = [sys.executable, "--cli-profile"]
                    else:
                        cmd = [sys.executable, "--cli-main"]
                else:
                    python_exe = sys.executable
                    cmd = [python_exe, script_path]

                proc = subprocess.Popen(
                    cmd,
                    cwd=self.base_dir,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    stdin=subprocess.DEVNULL,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    bufsize=1,
                    creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0,
                    env=env
                )
                self.running_process = proc

                activity_lock = threading.Lock()
                state_track = {"last_log_ts": time.time()}

                def _read_stdout():
                    suppressing_epipe = False
                    epipe_start_markers = (
                        "node:events:",
                        "Error: EPIPE: broken pipe",
                        "Emitted 'error' event on Socket instance",
                        "PipeTransport.send",
                        "RouteDispatcher",
                    )
                    epipe_body_markers = (
                        "throw er;",
                        "at Socket._write",
                        "at writeOrBuffer",
                        "at _write",
                        "at Writable.write",
                        "at PipeTransport.",
                        "at dispatcherConnection.",
                        "at DispatcherConnection.",
                        "at new Dispatcher",
                        "at new RouteDispatcher",
                        "at emitError",
                        "at processTicksAndRejections",
                        "at runNextTicks",
                        "at process.processImmediate",
                        "errno:",
                        "syscall:",
                        "code: 'EPIPE'",
                    )
                    try:
                        if proc.stdout is not None:
                            for line in proc.stdout:
                                with activity_lock:
                                    state_track["last_log_ts"] = time.time()
                                raw_s = line.rstrip()
                                is_stopping = bool(getattr(self, "_manual_stop_requested", False) or os.path.exists(stop_file))
                                if is_stopping:
                                    stripped = raw_s.strip()
                                    if any(m in raw_s for m in epipe_start_markers):
                                        suppressing_epipe = True
                                        continue
                                    if suppressing_epipe:
                                        if stripped.startswith("Node.js v"):
                                            suppressing_epipe = False
                                            continue
                                        if (
                                            not stripped
                                            or stripped in ("^", "{", "}")
                                            or any(m in raw_s for m in epipe_body_markers)
                                            or raw_s.startswith("    at ")
                                            or raw_s.startswith("  ")
                                        ):
                                            continue
                                        suppressing_epipe = False
                                self.log(raw_s)
                    except Exception:
                        pass

                reader_t = threading.Thread(target=_read_stdout, daemon=True)
                reader_t.start()

                proc_start_ts = time.time()
                pause_grace_ts = time.time()
                freeze_triggered = False

                while proc.poll() is None:
                    if getattr(self, "_manual_stop_requested", False) or getattr(self, "_auto_recover_generation", 0) != my_gen:
                        break
                    if os.path.exists(stop_file):
                        break
                    if os.path.exists(pause_file):
                        pause_grace_ts = time.time()
                        time.sleep(1.5)
                        continue

                    auto_rec_on = bool(getattr(self, "var_auto_recover", tk.BooleanVar(value=True)).get())
                    if is_main_auto and auto_rec_on:
                        with activity_lock:
                            last_alive_ts = max(proc_start_ts, state_track["last_log_ts"], pause_grace_ts)
                        if read_watchdog_heartbeat is not None:
                            try:
                                hb = read_watchdog_heartbeat(self.base_dir)
                                if isinstance(hb, dict) and int(hb.get("pid") or 0) == proc.pid:
                                    if str(hb.get("mode") or "") == "paused":
                                        pause_grace_ts = time.time()
                                        time.sleep(1.5)
                                        continue
                                    hb_ts = float(hb.get("activity_ts") or 0.0)
                                    if hb_ts > last_alive_ts:
                                        last_alive_ts = hb_ts
                            except Exception:
                                pass
                        silent_sec = time.time() - last_alive_ts
                        freeze_limit = float(self._get_freeze_timeout_sec())
                        if silent_sec >= freeze_limit:
                            freeze_triggered = True
                            self.log(
                                f"\n🚨 【フリーズ検知・自動リカバリ】 処理の進行が {silent_sec:.0f}秒間停止したため、"
                                f"固まったブラウザごと安全に強制終了し、前回の続きから自動再起動します...",
                                tag="WARN",
                            )
                            self._kill_process_tree_for_recovery(proc)
                            break

                    time.sleep(2.0)

                try:
                    ret_code = proc.wait(timeout=5)
                except Exception:
                    ret_code = -1
                try:
                    reader_t.join(timeout=2.0)
                except Exception:
                    pass

                manual_stopped = (
                    getattr(self, "_manual_stop_requested", False)
                    or getattr(self, "_auto_recover_generation", 0) != my_gen
                    or os.path.exists(stop_file)
                )
                auto_rec_on = bool(getattr(self, "var_auto_recover", tk.BooleanVar(value=True)).get())

                if is_main_auto and auto_rec_on and not manual_stopped and (freeze_triggered or ret_code != 0):
                    now_ts = time.time()
                    self._recovery_history = [ts for ts in getattr(self, "_recovery_history", []) if (now_ts - ts) < 900.0]
                    if len(self._recovery_history) >= 6:
                        self.log("⛔ 【自動リカバリ上限】15分以内に再起動が6回続いたため、安全のため自動再起動を停止します。", tag="ERROR")
                    else:
                        self._recovery_history.append(now_ts)
                        attempt_no = len(self._recovery_history)
                        if not freeze_triggered:
                            self.log(
                                f"\n⚠️ 【異常終了検知・自動リカバリ ({attempt_no}/6)】 実行プロセスが予期せず終了 (code={ret_code}) したため、"
                                f"残留ブラウザを整理して前回の続きから自動再起動します...",
                                tag="WARN",
                            )
                            self._cleanup_tool_browsers_for_recovery()
                        wait_sec = 3 if attempt_no <= 2 else 6
                        self.log(f"⏳ {wait_sec}秒後に前回の続きから自動再開します...", tag="INFO")
                        for _ in range(wait_sec * 2):
                            if getattr(self, "_manual_stop_requested", False) or os.path.exists(stop_file):
                                manual_stopped = True
                                break
                            time.sleep(0.5)
                        if not manual_stopped:
                            will_auto_restart = True
                            self.running_process = None
                            self.root.after(0, lambda sp=script_path, lb=label: self._run_script_in_thread(sp, lb, is_main_auto=True, resume_mode=True))
                            return

                self.log(f"\n<<< {label} が終了しました。\n")
            except Exception as e:
                self.log(f"❌ エラーが発生しました: {e}", tag="ERROR")
            finally:
                if not will_auto_restart:
                    self.running_process = None
                    self.root.after(0, lambda: self._set_ui_running(False))
                    self.root.after(500, self.reload_all_configs)

        t = threading.Thread(target=worker, daemon=True)
        t.start()

    def _run_command_in_thread(self, cmd, label, next_cmd=None):
        if self.running_process:
            messagebox.showinfo("実行中", "すでにプロセスが実行中です。")
            return

        self._set_ui_running(True)
        self.log(f"\n{'='*60}\n>>> {label} を実行中...\n{'='*60}")

        def worker():
            try:
                env = os.environ.copy()
                env["PYTHONIOENCODING"] = "utf-8"
                env["PYTHONUTF8"] = "1"
                env["X_AUTO_DM_BASE_DIR"] = self.base_dir
                self.running_process = subprocess.Popen(
                    cmd,
                    cwd=self.base_dir,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    stdin=subprocess.DEVNULL,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    bufsize=1,
                    creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0,
                    env=env
                )
                for line in self.running_process.stdout:
                    self.log(line.rstrip())
                self.running_process.wait()

                if next_cmd:
                    self.log(f"\n>>> 次の処理を実行中: {' '.join(next_cmd)} ...")
                    self.running_process = subprocess.Popen(
                        next_cmd,
                        cwd=self.base_dir,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.STDOUT,
                        stdin=subprocess.DEVNULL,
                        text=True,
                        encoding="utf-8",
                        errors="replace",
                        bufsize=1,
                        creationflags=subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0,
                        env=env
                    )
                    for line in self.running_process.stdout:
                        self.log(line.rstrip())
                    self.running_process.wait()

                self.log(f"\n<<< {label} が正常に完了しました！\n", tag="SUCCESS")
            except Exception as e:
                self.log(f"❌ エラー: {e}", tag="ERROR")
            finally:
                self.running_process = None
                self.root.after(0, lambda: self._set_ui_running(False))
                self.root.after(500, self.reload_all_configs)

        t = threading.Thread(target=worker, daemon=True)
        t.start()

    def _toggle_pause_process(self):
        pause_file = os.path.join(self.base_dir, ".pause")
        if os.path.exists(pause_file):
            try:
                os.remove(pause_file)
            except Exception:
                pass
            self.btn_pause.config(text="⏸️ 一時停止 (ウィンドウ保持)", bg="#F59E0B")
            try:
                self.pause_banner.pack_forget()
            except Exception:
                pass
            self.log("▶️ 【処理再開】一時停止を解除しました。自動実行を再開します。", tag="SUCCESS")
        else:
            try:
                with open(pause_file, "w", encoding="utf-8") as f:
                    f.write("paused")
            except Exception as e:
                self.log(f"⚠️ 一時停止フラグ作成エラー: {e}", tag="ERROR")
            self.btn_pause.config(text="▶️ 処理を再開 (編集完了)", bg="#10B981")
            try:
                self.pause_banner.pack(fill=tk.X, padx=8, pady=(2, 4), before=self.opt_box)
            except Exception:
                pass
            self.log("⏸️ 【一時停止】ブラウザウィンドウを開いたまま待機状態に入りました。", tag="WARN")
            self.log("   ※ アカウント編集やプロフィールの確認、設定変更を行ってください。")
            self.log("   ※ 完了したら「▶️ 処理を再開 (編集完了)」ボタンをクリックすると処理を再開します。")

    def _start_edit_browser_process(self):
        script = os.path.join(self.script_dir, "edit_account.py")
        if not getattr(sys, 'frozen', False) and not os.path.exists(script):
            messagebox.showinfo("案内", "edit_account.py が見つかりません。")
            return
        self._run_script_in_thread(script, "【アカウント編集用ブラウザ起動】")

    def _start_profile_launcher_process(self):
        """正規 Chrome カスタムプロファイル起動ツール (chrome_launcher) を実行"""
        default_name = ""
        try:
            if hasattr(self, "accounts_data") and self.accounts_data:
                default_name = normalize_screen_name(str(self.accounts_data[0].get("アカウントID", "")))
        except Exception:
            pass

        prof_name = simpledialog.askstring(
            "Chrome カスタムプロファイル起動 (chrome_launcher)",
            "作成・使用するプロファイル名を入力してください:\n(例: wqwq1320)",
            initialvalue=default_name,
            parent=self.root
        )
        if prof_name is None:
            return

        prof_name = prof_name.strip()

        if getattr(sys, 'frozen', False):
            if not prof_name:
                messagebox.showinfo("案内", "作成・ログインするプロファイル名（アカウントID）を入力してください。")
                return
            self._run_command_in_thread(
                [sys.executable, "--cli-profile", prof_name],
                f"【Chromeプロファイル手動ログイン (@{prof_name})】"
            )
            return

        script = os.path.join(self.script_dir, "chrome_launcher.py")
        bat_candidates = [
            os.path.join(self.base_dir, "tools", "chrome_launcher.bat"),
            os.path.join(self.base_dir, "chrome_launcher.bat"),
        ]
        bat_script = next((p for p in bat_candidates if os.path.exists(p)), "")
        py_console = sys.executable
        if sys.platform == "win32" and py_console.lower().endswith("pythonw.exe"):
            cand = os.path.join(os.path.dirname(py_console), "python.exe")
            if os.path.isfile(cand):
                py_console = cand
        child_env = os.environ.copy()
        child_env["X_AUTO_DM_BASE_DIR"] = self.base_dir
        if prof_name:
            if os.path.exists(bat_script):
                subprocess.Popen(f'start cmd /k ""{bat_script}" "{prof_name}""', shell=True, cwd=self.base_dir, env=child_env)
            elif os.path.exists(script):
                subprocess.Popen(f'start cmd /k ""{py_console}" "{script}" "{prof_name}""', shell=True, cwd=self.base_dir, env=child_env)
            else:
                messagebox.showerror("エラー", "chrome_launcher.py または chrome_launcher.bat が見つかりません。")
        else:
            if os.path.exists(bat_script):
                subprocess.Popen(f'start cmd /k "{bat_script}"', shell=True, cwd=self.base_dir, env=child_env)
            elif os.path.exists(script):
                subprocess.Popen(f'start cmd /k ""{py_console}" "{script}""', shell=True, cwd=self.base_dir, env=child_env)
            else:
                messagebox.showerror("エラー", "chrome_launcher が見つかりません。")

    def _kill_process_tree(self, proc, graceful_wait_sec: float = 2.0):
        """停止フラグ通知後に一定時間グレースフル終了を待機し、残存子プロセス（Playwright / Chrome / Node等）を安全終了"""
        try:
            stop_file = os.path.join(self.base_dir, ".stop")
            with open(stop_file, "w", encoding="utf-8") as f:
                f.write(str(time.time()))
        except Exception:
            pass

        if not proc:
            return
        try:
            wait_limit = max(0.0, float(graceful_wait_sec or 0.0))
            if wait_limit > 0.0 and proc.poll() is None:
                deadline = time.time() + wait_limit
                while time.time() < deadline:
                    if proc.poll() is not None:
                        return
                    time.sleep(0.1)

            if proc.poll() is not None:
                return

            pid = proc.pid
            if sys.platform == "win32":
                subprocess.run(["taskkill", "/F", "/T", "/PID", str(pid)], capture_output=True, timeout=5, creationflags=subprocess.CREATE_NO_WINDOW)
            else:
                proc.terminate()
                try:
                    proc.wait(timeout=1.0)
                except Exception:
                    proc.kill()
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass

    def on_window_close(self):
        """アプリ終了ハンドラー: ウィンドウを閉じたら裏で動いている全処理・ブラウザ・サブプロセスを確実に全終了"""
        try:
            self._manual_stop_requested = True
            self._auto_recover_generation = getattr(self, "_auto_recover_generation", 0) + 1
            if mark_runtime_clean_stop is not None:
                try:
                    mark_runtime_clean_stop(self.base_dir, clear_cursors=False)
                except Exception:
                    pass
            stop_file = os.path.join(self.base_dir, ".stop")
            try:
                with open(stop_file, "w", encoding="utf-8") as f:
                    f.write("stop")
            except Exception:
                pass
            if self.running_process:
                self._kill_process_tree(self.running_process, graceful_wait_sec=1.2)
                self.running_process = None
            pause_file = os.path.join(self.base_dir, ".pause")
            if os.path.exists(pause_file):
                try:
                    os.remove(pause_file)
                except Exception:
                    pass
        except Exception:
            pass
        finally:
            try:
                self.root.destroy()
            except Exception:
                pass
            os._exit(0)

    def _stop_process(self):
        self._manual_stop_requested = True
        self._auto_recover_generation = getattr(self, "_auto_recover_generation", 0) + 1
        if mark_runtime_clean_stop is not None:
            try:
                mark_runtime_clean_stop(self.base_dir, clear_cursors=False)
            except Exception:
                pass
        pause_file = os.path.join(self.base_dir, ".pause")
        if os.path.exists(pause_file):
            try:
                os.remove(pause_file)
            except Exception:
                pass
        stop_file = os.path.join(self.base_dir, ".stop")
        try:
            with open(stop_file, "w", encoding="utf-8") as f:
                f.write("stop")
        except Exception:
            pass
        if self.running_process:
            self._kill_process_tree(self.running_process, graceful_wait_sec=2.0)
            self.running_process = None
            self.log("\n🛑 プロセスおよびブラウザを安全に停止しました。", tag="WARN")
            self._set_ui_running(False)

    def _set_ui_running(self, running: bool):
        state_btn = tk.DISABLED if running else tk.NORMAL
        state_stop = tk.NORMAL if running else tk.DISABLED
        self.btn_run_main.config(state=state_btn)
        self.btn_run_test.config(state=state_btn)
        self.btn_run_setup.config(state=state_btn)
        self.btn_stop.config(state=state_stop)
        
        # 一時停止ボタンは常に有効（待機中もクリック可能で、事前に一時停止モード待機をセット可能）
        pause_file = os.path.join(self.base_dir, ".pause")
        is_paused = os.path.exists(pause_file)
        if is_paused:
            self.btn_pause.config(state=tk.NORMAL, text="▶️ 処理を再開 (編集完了)", bg="#10B981")
            try:
                self.pause_banner.pack(fill=tk.X, padx=8, pady=(2, 4), before=self.opt_box)
            except Exception:
                pass
        else:
            self.btn_pause.config(state=tk.NORMAL, text="⏸️ 一時停止 (ウィンドウ保持)", bg="#F59E0B")
            try:
                self.pause_banner.pack_forget()
            except Exception:
                pass

        if not running and not is_paused:
            if os.path.exists(pause_file):
                try:
                    os.remove(pause_file)
                except Exception:
                    pass

    def log(self, message, tag=None):
        if not tag:
            if "✅" in message or "SUCCESS" in message or "成功" in message:
                tag = "SUCCESS"
            elif "❌" in message or "ERROR" in message or "失敗" in message or "⛔" in message:
                tag = "ERROR"
            elif "⚠️" in message or "WARN" in message or "スキップ" in message or "🌙" in message:
                tag = "WARN"
            elif ">>>" in message or "ℹ️" in message or "🪶" in message or "🧹" in message:
                tag = "INFO"

        if threading.current_thread() is threading.main_thread():
            self._append_log_ui(message, tag)
        else:
            try:
                self.root.after(0, lambda m=message, t=tag: self._append_log_ui(m, t))
            except Exception:
                pass

    def _append_log_ui(self, message, tag=None):
        try:
            if tag:
                self.log_text.insert(tk.END, message + "\n", tag)
            else:
                self.log_text.insert(tk.END, message + "\n")
            self._log_insert_count = getattr(self, "_log_insert_count", 0) + 1
            is_low_spec = bool(hasattr(self, "var_low_spec") and self.var_low_spec.get())
            max_lines = 400 if is_low_spec else 800
            if self._log_insert_count % 25 == 0:
                line_cnt = int(float(self.log_text.index("end-1c").split(".")[0]))
                if line_cnt > max_lines:
                    trim_to = line_cnt - max_lines + 1
                    self.log_text.delete("1.0", f"{trim_to}.0")
            self.log_text.see(tk.END)
        except Exception:
            pass

    def _clear_log(self):
        self.log_text.delete("1.0", tk.END)

    def _open_file(self, filename):
        path = os.path.join(self.base_dir, filename)
        if os.path.exists(path):
            os.startfile(path)
        else:
            messagebox.showwarning("ファイル未発見", f"{filename} が見つかりません。")

if __name__ == "__main__":
    multiprocessing.freeze_support()
    try:
        if len(sys.argv) > 1 and sys.argv[1] == "--cli-main":
            import main
            main.main()
            sys.exit(0)
        elif len(sys.argv) > 1 and sys.argv[1] == "--cli-test":
            import test_single
            test_single.main()
            sys.exit(0)
        elif len(sys.argv) > 1 and sys.argv[1] == "--cli-edit":
            import edit_account
            edit_account.main()
            sys.exit(0)
        elif len(sys.argv) > 1 and sys.argv[1] == "--cli-profile":
            import chrome_launcher as _prof_mod
            if len(sys.argv) > 2:
                sys.argv = [sys.argv[0]] + sys.argv[2:]
            else:
                sys.argv = [sys.argv[0]]
            _prof_mod.main()
            sys.exit(0)
        else:
            ensure_gui_without_console(os.path.abspath(__file__))
            root = tk.Tk()
            app = AppLauncherGUI(root)
            try:
                get_screenshot_dir(app.base_dir)
            except Exception:
                pass
            build_info = os.path.join(app.base_dir, "BUILD_INFO.txt")
            if os.path.isfile(build_info):
                try:
                    with open(build_info, "r", encoding="utf-8") as bf:
                        first_line = bf.readline().strip()
                    if first_line:
                        app.log(f"ℹ️ ビルド情報: {first_line}")
                except Exception:
                    pass
            root.mainloop()
    except Exception as e:
        _report_startup_crash("起動エラー", e)
        sys.exit(1)
