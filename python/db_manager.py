"""
SQLite3 データベース管理 (アカウント名.db)
- 送信済みアカウントの重複防止
- アカウント別・アクション別の履歴管理
"""

import sqlite3
import os
import sys
import re
import json
import time
import random
import threading
from datetime import datetime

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

def normalize_tweet_url_and_id(url: str) -> tuple[str, str]:
    """
    X(Twitter)のポストURLを正規化し、(正規化URL, ツイートID) を返す。
    例:
    - "https://twitter.com/UserA/status/12345?s=20" -> ("https://x.com/UserA/status/12345", "12345")
    - "https://x.com/UserA/status/12345/photo/1" -> ("https://x.com/UserA/status/12345", "12345")
    - "https://x.com/i/web/status/12345" -> ("https://x.com/i/web/status/12345", "12345")
    """
    if not url:
        return "", ""
    raw = str(url).strip()
    m = re.search(r'(?:https?://)?(?:www\.|mobile\.)?(?:x|twitter)\.com/(?:i/web|([^/?#]+))/status/(\d+)', raw, re.IGNORECASE)
    if m:
        handle = (m.group(1) or "").strip().lstrip("@")
        tweet_id = m.group(2).strip()
        if handle and handle.lower() != "i":
            return f"https://x.com/{handle}/status/{tweet_id}", tweet_id
        return f"https://x.com/i/web/status/{tweet_id}", tweet_id
    return "", ""

def normalize_tweet_url(url: str) -> str:
    """正規化されたポストURLを返す（/status/を含まない場合は空文字）"""
    norm, _ = normalize_tweet_url_and_id(url)
    return norm

def normalize_action_type(action_type: str) -> str:
    a = str(action_type or "DM").strip().upper()
    if a in ("REPLY", "REPLY_AI"):
        return "REPLY"
    if a in ("QUOTE", "QUOTE_AI", "QUOTE_RT", "QUOTE_RT_AI"):
        return "QUOTE"
    if a in ("LIKE",):
        return "LIKE"
    if a in ("FOLLOW",):
        return "FOLLOW"
    if a in ("DM",):
        return "DM"
    return a

def sanitize_filename(name: str) -> str:
    """Windowsで使用不可能な記号を安全なアンダースコアに置換"""
    clean = normalize_screen_name(name)
    if not clean:
        clean = re.sub(r'[\/*?:"<>|]', '_', str(name).strip())
    if not clean:
        clean = "unknown_account"
    return clean

def get_db_dir(base_dir: str) -> str:
    """dbフォルダ (またはdb) のパスを取得し、無ければ自動作成"""
    for folder_name in ["dbフォルダ", "db", "dbs"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    default_p = os.path.join(base_dir, "dbフォルダ")
    os.makedirs(default_p, exist_ok=True)
    return default_p

def get_account_db_path(base_dir: str, account_name: str) -> str:
    """アカウント名に応じた個別DBパス (dbフォルダ/アカウント名.DB) を取得"""
    db_dir = get_db_dir(base_dir)
    safe_name = sanitize_filename(account_name)
    p_upper = os.path.join(db_dir, f"{safe_name}.DB")
    p_lower = os.path.join(db_dir, f"{safe_name}.db")
    if os.path.exists(p_lower):
        return p_lower
    return p_upper

def get_log_dir(base_dir: str) -> str:
    """logフォルダ (またはlog) のパスを取得し、無ければ自動作成"""
    for folder_name in ["logフォルダ", "log", "logs"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    default_p = os.path.join(base_dir, "logフォルダ")
    os.makedirs(default_p, exist_ok=True)
    return default_p

def get_account_log_path(base_dir: str, account_name: str) -> str:
    """アカウント名に応じた個別ログファイルパス (logフォルダ/アカウント名.log) を取得"""
    log_dir = get_log_dir(base_dir)
    safe_name = sanitize_filename(account_name)
    return os.path.join(log_dir, f"{safe_name}.log")

def get_screenshot_dir(base_dir: str) -> str:
    """スクショフォルダのパスを取得し、無ければ自動作成"""
    for folder_name in ["スクショフォルダ", "screenshots", "screenshot", "error_screenshots"]:
        p = os.path.join(base_dir, folder_name)
        if os.path.isdir(p):
            return p
    default_p = os.path.join(base_dir, "スクショフォルダ")
    os.makedirs(default_p, exist_ok=True)
    return default_p

def get_saved_passcodes(base_dir: str) -> dict:
    """保存されたアカウント別DMパスコード一覧を取得（初回入力のみで永続再利用・表記ゆれ完全吸収）"""
    db_dir = get_db_dir(base_dir)
    passcode_file = os.path.join(db_dir, "saved_passcodes.json")
    result = {}
    if os.path.exists(passcode_file):
        try:
            with open(passcode_file, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    result = data
        except Exception:
            pass
    return result

def save_account_passcode(base_dir: str, account_id: str, passcode: str) -> bool:
    """アカウントのDMパスコードを永続保存（初回入力のみで次回以降は完全自動）"""
    if not account_id or not passcode:
        return False
    clean_acc = normalize_screen_name(account_id)
    if not clean_acc:
        clean_acc = str(account_id).strip().lstrip("@")
    clean_p = str(passcode).strip().strip("'").strip('"')
    if clean_p.endswith(".0") and clean_p[:-2].isdigit():
        clean_p = clean_p[:-2]
    
    db_dir = get_db_dir(base_dir)
    passcode_file = os.path.join(db_dir, "saved_passcodes.json")
    try:
        data = {}
        if os.path.exists(passcode_file):
            try:
                with open(passcode_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        data[clean_acc] = clean_p
        data[clean_acc.lower()] = clean_p
        data[str(account_id).strip()] = clean_p
        data[str(account_id).strip().lower()] = clean_p
        data[f"@{clean_acc}"] = clean_p
        data[f"@{clean_acc.lower()}"] = clean_p
        with open(passcode_file, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        return True
    except Exception as e:
        print(f"⚠️ パスコード保存エラー: {e}")
        return False

def update_excel_passcode(base_dir: str, account_id: str, passcode: str) -> bool:
    """アカウント名.xlsx (<account_id>.xlsx) の動作設定シート（「動作設定DM/リプライ/引用リツイート」または旧「動作設定」）へDMパスコードを保存"""
    if not account_id or not passcode:
        return False
    clean_acc = normalize_screen_name(account_id) or str(account_id).strip().lstrip("@")
    candidates = [
        os.path.join(base_dir, f"{clean_acc}.xlsx"),
        os.path.join(base_dir, f"@{clean_acc}.xlsx"),
        os.path.join(base_dir, f"アカウント名_{clean_acc}.xlsx"),
        os.path.join(base_dir, "アカウント名.xlsx"),
    ]
    if os.path.isdir(base_dir):
        try:
            for fname in os.listdir(base_dir):
                if fname.lower().endswith(".xlsx") and not fname.startswith("~$") and fname != "アカウント情報.xlsx":
                    stem = os.path.splitext(fname)[0].lstrip("@").strip().lower()
                    if stem == clean_acc.lower():
                        candidates.insert(0, os.path.join(base_dir, fname))
        except Exception:
            pass

    seen = set()
    for excel_path in candidates:
        if not excel_path or excel_path in seen or not os.path.exists(excel_path):
            continue
        seen.add(excel_path)
        try:
            import openpyxl
            wb = openpyxl.load_workbook(excel_path)
            target_sheets = []
            for sname in ["DM", "DM_設定", "DM設定"]:
                if sname in wb.sheetnames:
                    cand_ws = wb[sname]
                    if sname == "DM":
                        is_comb = False
                        for r_i in range(1, min(cand_ws.max_row + 1, 25)):
                            c0 = str(cand_ws.cell(row=r_i, column=1).value or "").strip()
                            if c0.startswith(("【動作パラメータ", "▼")) or "命令実行" in c0 or "DMパスコード" in c0:
                                is_comb = True
                                break
                        if not is_comb:
                            continue
                    target_sheets.append(cand_ws)
                    break
            if not target_sheets:
                target_sheets = [
                    wb[sname]
                    for sname in ["動作設定DM", "動作設定リプライ", "動作設定引用リツイート"]
                    if sname in wb.sheetnames
                ]
            if not target_sheets:
                for sname in ["動作設定", "設定", "アクション設定", "基本設定"]:
                    if sname in wb.sheetnames:
                        target_sheets.append(wb[sname])
                        break

            if target_sheets:
                for op_sheet in target_sheets:
                    found_row = None
                    action_header_row = None
                    for row_idx in range(1, op_sheet.max_row + 1):
                        col0 = str(op_sheet.cell(row=row_idx, column=1).value or "").strip()
                        col0_clean = col0.replace(" ", "").replace("　", "").replace("_", "").lower()
                        if any(k in col0_clean for k in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "dmpin", "passcode"]):
                            found_row = row_idx
                            break
                        if ("【アクション別" in col0 or "【実行後" in col0) and action_header_row is None:
                            action_header_row = row_idx
                    if found_row is not None:
                        op_sheet.cell(row=found_row, column=2).value = str(passcode)
                    else:
                        insert_at = action_header_row if action_header_row and action_header_row > 2 else (op_sheet.max_row + 1)
                        if action_header_row and action_header_row > 2:
                            op_sheet.insert_rows(insert_at)
                        op_sheet.cell(row=insert_at, column=1).value = "DMパスコード(不要時は空欄)"
                        op_sheet.cell(row=insert_at, column=2).value = str(passcode)
                        op_sheet.cell(row=insert_at, column=3).value = "暗号化DM・PIN自動入力用パスコード（数字4桁等・不要時は空欄）"
                try:
                    from config_manager import normalize_workbook_styles
                    normalize_workbook_styles(wb, repair_buffer_rows=True)
                except Exception:
                    pass
                wb.save(excel_path)
                wb.close()
                return True
            wb.close()
        except Exception:
            pass
    return False

class AccountLogger:
    """アカウントごとの個別ログ管理 (コンソール出力 ＋ logフォルダ/アカウント名.log への保存)"""
    def __init__(self, account_name: str, base_dir: str):
        self.account_name = account_name
        self.base_dir = base_dir
        self.log_path = get_account_log_path(base_dir, account_name)
        parent = os.path.dirname(os.path.abspath(self.log_path))
        if parent:
            os.makedirs(parent, exist_ok=True)

    def log(self, msg: str):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        formatted = f"[{now}] {msg}"
        try:
            print(formatted, flush=True)
        except Exception:
            try:
                enc = sys.stdout.encoding or "utf-8"
                safe_msg = formatted.encode(enc, errors="replace").decode(enc)
                print(safe_msg, flush=True)
            except Exception:
                pass
        try:
            with open(self.log_path, "a", encoding="utf-8", errors="replace") as f:
                f.write(formatted + "\n")
        except Exception:
            pass

class DatabaseManager:
    """
    アカウント名.DB のSQLite3管理
    - アクションごとにテーブル分離:
      - dm_history     (ユーザー単位: @ユーザー名)
      - follow_history (ユーザー単位: @ユーザー名)
      - reply_history  (取得URL単位: 正規化ポストURL / tweet_id)
      - quote_history  (取得URL単位: 正規化ポストURL / tweet_id)
      - like_history   (取得URL単位: 正規化ポストURL / tweet_id)
    """
    USER_SCOPED_ACTIONS = {"DM", "FOLLOW"}
    URL_SCOPED_ACTIONS = {"REPLY", "QUOTE", "LIKE"}
    ACTION_TABLE_MAP = {
        "DM": "dm_history",
        "FOLLOW": "follow_history",
        "REPLY": "reply_history",
        "QUOTE": "quote_history",
        "LIKE": "like_history",
    }
    SUCCESS_STATUSES = (
        "SUCCESS",
        "ALREADY_FOLLOWING",
        "ALREADY_LIKED",
        "送信完了",
        "フォロー済",
        "いいね済",
    )

    def __init__(self, db_path: str = "アカウント名.db"):
        self.db_path = db_path
        parent = os.path.dirname(os.path.abspath(self.db_path))
        if parent:
            os.makedirs(parent, exist_ok=True)
        self._init_db()

    def _get_connection(self):
        return sqlite3.connect(self.db_path, timeout=10.0)

    def _init_db(self):
        """アクション別テーブルの初期化と旧 sent_history からの自動移行"""
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS db_meta (
                    key TEXT PRIMARY KEY,
                    value TEXT
                )
            """)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS unavailable_users (
                    username_key TEXT PRIMARY KEY COLLATE NOCASE,
                    reason TEXT DEFAULT '',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            for table_name in self.ACTION_TABLE_MAP.values():
                cursor.execute(f"""
                    CREATE TABLE IF NOT EXISTS {table_name} (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        target_key TEXT NOT NULL COLLATE NOCASE,
                        target_screen_name TEXT NOT NULL,
                        target_url TEXT DEFAULT '',
                        tweet_id TEXT DEFAULT '',
                        account_id_used TEXT,
                        action_type TEXT NOT NULL,
                        status TEXT NOT NULL,
                        source_type TEXT DEFAULT 'fixed',
                        snippet TEXT,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                        UNIQUE(target_key)
                    )
                """)
                cursor.execute(f"PRAGMA table_info({table_name})")
                existing_cols = {c[1] for c in cursor.fetchall()}
                if "source_type" not in existing_cols:
                    cursor.execute(f"ALTER TABLE {table_name} ADD COLUMN source_type TEXT DEFAULT 'fixed'")
                cursor.execute(f"""
                    CREATE INDEX IF NOT EXISTS idx_{table_name}_key
                    ON {table_name}(target_key)
                """)
                cursor.execute(f"""
                    CREATE INDEX IF NOT EXISTS idx_{table_name}_tid
                    ON {table_name}(tweet_id)
                """)

            # 互換性および旧データの自動移行（1回のみ）
            cursor.execute("SELECT value FROM db_meta WHERE key = 'migrated_action_tables_v2'")
            migrated_row = cursor.fetchone()
            if not migrated_row:
                cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='sent_history'")
                if cursor.fetchone():
                    cursor.execute("PRAGMA table_info(sent_history)")
                    hist_cols = {c[1] for c in cursor.fetchall()}
                    snip_col = "snippet" if "snippet" in hist_cols else ("sent_message_snippet" if "sent_message_snippet" in hist_cols else "''")
                    cursor.execute(f"""
                        SELECT target_screen_name, account_id_used, action_type, status, {snip_col}, created_at
                        FROM sent_history
                        ORDER BY id ASC
                    """)
                    for row in cursor.fetchall():
                        raw_target, acc_used, raw_act, st, snip, created_at = row
                        act = normalize_action_type(raw_act)
                        table_name = self.ACTION_TABLE_MAP.get(act)
                        if not table_name:
                            continue
                        clean_name = normalize_screen_name(raw_target)
                        if not clean_name:
                            continue
                        if act in self.USER_SCOPED_ACTIONS:
                            t_key = clean_name.lower()
                            t_url = f"https://x.com/{clean_name}"
                            tid = ""
                        else:
                            norm_u, tid = normalize_tweet_url_and_id(raw_target)
                            if norm_u and tid:
                                t_key = norm_u.lower()
                                t_url = norm_u
                            else:
                                # 旧DBはユーザー名のみ記録だったため、履歴表示用に保持しつつ新ツイートURLをブロックしないよう tid='' とする
                                t_key = f"https://x.com/{clean_name.lower()}"
                                t_url = f"https://x.com/{clean_name}"
                                tid = ""
                        cursor.execute(f"""
                            INSERT OR IGNORE INTO {table_name}
                            (target_key, target_screen_name, target_url, tweet_id, account_id_used, action_type, status, snippet, created_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """, (t_key, clean_name, t_url, tid, acc_used, act, st, snip, created_at))

                cursor.execute("""
                    INSERT OR REPLACE INTO db_meta (key, value)
                    VALUES ('migrated_action_tables_v2', '1')
                """)

            # 既存の凍結・存在しない・削除済み記録を unavailable_users へ同期（旧DB移行データも含めて同期）
            for table_name in self.ACTION_TABLE_MAP.values():
                cursor.execute(f"""
                    SELECT target_screen_name, status, snippet FROM {table_name}
                    WHERE status IN ('SUSPENDED', 'UNAVAILABLE')
                       OR snippet LIKE '%凍結%'
                       OR snippet LIKE '%存在しない%'
                       OR snippet LIKE '%存在しません%'
                       OR snippet LIKE '%削除済み%'
                       OR LOWER(snippet) LIKE '%suspended%'
                       OR LOWER(snippet) LIKE '%doesn''t exist%'
                """)
                for r_name, r_st, r_snip in cursor.fetchall():
                    cn = normalize_screen_name(r_name).lower()
                    if cn:
                        cursor.execute("""
                            INSERT OR IGNORE INTO unavailable_users (username_key, reason)
                            VALUES (?, ?)
                        """, (cn, f"{r_st}: {r_snip or ''}"[:120]))

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS auto_delete_queue (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    action_type TEXT NOT NULL,
                    target_key TEXT NOT NULL COLLATE NOCASE,
                    target_screen_name TEXT NOT NULL DEFAULT '',
                    target_url TEXT DEFAULT '',
                    tweet_id TEXT DEFAULT '',
                    own_post_url TEXT DEFAULT '',
                    own_tweet_id TEXT DEFAULT '',
                    account_id_used TEXT DEFAULT '',
                    snippet TEXT DEFAULT '',
                    executed_at REAL NOT NULL,
                    delete_after_seconds REAL NOT NULL DEFAULT 0,
                    scheduled_delete_at REAL NOT NULL,
                    status TEXT NOT NULL DEFAULT 'PENDING',
                    attempts INTEGER NOT NULL DEFAULT 0,
                    last_error TEXT DEFAULT '',
                    deleted_at REAL DEFAULT 0,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                    UNIQUE(action_type, target_key)
                )
            """)
            cursor.execute("""
                CREATE INDEX IF NOT EXISTS idx_auto_delete_due
                ON auto_delete_queue(status, scheduled_delete_at)
            """)
            cursor.execute("""
                CREATE INDEX IF NOT EXISTS idx_auto_delete_act
                ON auto_delete_queue(action_type, status)
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS recent_sent_texts (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    account_id TEXT NOT NULL DEFAULT '' COLLATE NOCASE,
                    action_type TEXT NOT NULL,
                    sent_text TEXT NOT NULL,
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            cursor.execute("""
                CREATE INDEX IF NOT EXISTS idx_recent_sent_lookup
                ON recent_sent_texts(account_id, action_type, id DESC)
            """)

            cursor.execute("""
                CREATE TABLE IF NOT EXISTS incoming_dm_replies (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    conversation_key TEXT NOT NULL COLLATE NOCASE UNIQUE,
                    partner_screen_name TEXT DEFAULT '',
                    convo_url TEXT DEFAULT '',
                    last_incoming_text TEXT DEFAULT '',
                    reply_text TEXT DEFAULT '',
                    source_type TEXT DEFAULT 'fixed',
                    status TEXT NOT NULL DEFAULT 'SUCCESS',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            cursor.execute("""
                CREATE TABLE IF NOT EXISTS incoming_mention_replies (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    target_key TEXT NOT NULL COLLATE NOCASE UNIQUE,
                    tweet_id TEXT DEFAULT '',
                    target_screen_name TEXT DEFAULT '',
                    target_url TEXT DEFAULT '',
                    incoming_text TEXT DEFAULT '',
                    reply_text TEXT DEFAULT '',
                    source_type TEXT DEFAULT 'fixed',
                    status TEXT NOT NULL DEFAULT 'SUCCESS',
                    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            cursor.execute("""
                CREATE INDEX IF NOT EXISTS idx_incoming_mention_tid
                ON incoming_mention_replies(tweet_id)
            """)

            conn.commit()

    def is_user_unavailable(self, target_screen_name: str) -> bool:
        """凍結・存在しない・削除済みアカウントとして共通ブラックリストに記録済みのユーザーかを判定"""
        clean_name = normalize_screen_name(target_screen_name).lower()
        if not clean_name:
            return False
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT 1 FROM unavailable_users WHERE LOWER(username_key) = ?", (clean_name,))
            return cursor.fetchone() is not None

    def is_registered_in_db(self, target_screen_name: str, action_type: str = "DM", target_url: str = "") -> bool:
        """
        指定アクションテーブルに「すでに何らかの履歴が登録されているか」を判定（成功・拒否・凍結・スキップ等を問わず完全新規判定用）
        - DM / FOLLOW: ユーザー単位 (@ユーザー名)
        - REPLY / QUOTE / LIKE: 取得URL単位 (正規化ポストURL / tweet_id)
        """
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name:
            return False

        with self._get_connection() as conn:
            cursor = conn.cursor()
            if act in self.USER_SCOPED_ACTIONS:
                clean_name = normalize_screen_name(target_screen_name).lower()
                if not clean_name:
                    return False
                cursor.execute(f"""
                    SELECT id FROM {table_name}
                    WHERE LOWER(target_key) = ?
                    LIMIT 1
                """, (clean_name,))
                return cursor.fetchone() is not None
            else:
                norm_url, tweet_id = normalize_tweet_url_and_id(target_url)
                if not tweet_id and "/status/" in str(target_screen_name or ""):
                    norm_url, tweet_id = normalize_tweet_url_and_id(target_screen_name)
                if not tweet_id:
                    return False
                cursor.execute(f"""
                    SELECT id FROM {table_name}
                    WHERE tweet_id = ? OR LOWER(target_key) = ?
                    LIMIT 1
                """, (tweet_id, norm_url.lower()))
                return cursor.fetchone() is not None

    def is_already_sent(self, target_screen_name: str, action_type: str = "DM", target_url: str = "") -> bool:
        """
        アクション種別に応じた重複実行チェック (成功ステータスのみ対象)
        - DM / FOLLOW: ユーザー単位 (@ユーザー名)
        - REPLY / QUOTE / LIKE: 取得URL単位 (正規化ポストURL / tweet_id)
        """
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name:
            return False

        placeholders = ",".join("?" for _ in self.SUCCESS_STATUSES)
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if act in self.USER_SCOPED_ACTIONS:
                clean_name = normalize_screen_name(target_screen_name).lower()
                if not clean_name:
                    return False
                cursor.execute(f"""
                    SELECT id FROM {table_name}
                    WHERE LOWER(target_key) = ?
                      AND status IN ({placeholders})
                """, (clean_name, *self.SUCCESS_STATUSES))
                return cursor.fetchone() is not None
            else:
                norm_url, tweet_id = normalize_tweet_url_and_id(target_url)
                if not tweet_id and "/status/" in str(target_screen_name or ""):
                    norm_url, tweet_id = normalize_tweet_url_and_id(target_screen_name)
                if not tweet_id:
                    # ツイートURLが未確定の段階（ユーザー名のみの登録など）ではここではブロックせず、
                    # 実際の最新ツイートURLを取得したタイミングで再チェックする
                    return False
                cursor.execute(f"""
                    SELECT id FROM {table_name}
                    WHERE (tweet_id = ? OR LOWER(target_key) = ?)
                      AND status IN ({placeholders})
                """, (tweet_id, norm_url.lower(), *self.SUCCESS_STATUSES))
                return cursor.fetchone() is not None

    def record_sent(self, target_screen_name: str, account_id: str, action_type: str, status: str, snippet: str = "", target_url: str = "", source_type: str = ""):
        """送信・実行履歴をアクション別テーブルに登録（重複時は上書き更新）"""
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name:
            return

        norm_url, tweet_id = normalize_tweet_url_and_id(target_url)
        if not norm_url and "/status/" in str(target_screen_name or ""):
            norm_url, tweet_id = normalize_tweet_url_and_id(target_screen_name)

        clean_name = normalize_screen_name(target_screen_name) or normalize_screen_name(norm_url)
        if not clean_name and not norm_url:
            return

        if act in self.USER_SCOPED_ACTIONS:
            target_key = clean_name.lower()
            stored_url = norm_url or (f"https://x.com/{clean_name}" if clean_name else "")
            stored_tid = tweet_id
        else:
            if norm_url and tweet_id:
                target_key = norm_url.lower()
                stored_url = norm_url
                stored_tid = tweet_id
            else:
                target_key = f"https://x.com/{clean_name.lower()}"
                stored_url = f"https://x.com/{clean_name}"
                stored_tid = ""

        src_val = str(source_type or "").strip().lower()
        if src_val not in ("ai", "fixed"):
            src_val = "fixed"

        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"""
                INSERT INTO {table_name}
                (target_key, target_screen_name, target_url, tweet_id, account_id_used, action_type, status, source_type, snippet, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, datetime('now', 'localtime'))
                ON CONFLICT(target_key)
                DO UPDATE SET
                    target_screen_name = excluded.target_screen_name,
                    target_url = excluded.target_url,
                    tweet_id = excluded.tweet_id,
                    status = excluded.status,
                    source_type = excluded.source_type,
                    account_id_used = excluded.account_id_used,
                    snippet = excluded.snippet,
                    created_at = datetime('now', 'localtime')
            """, (target_key, clean_name, stored_url, stored_tid, account_id, act, status, src_val, snippet))

            st_upper = str(status or "").upper()
            snip_str = str(snippet or "")
            snip_lower = snip_str.lower()
            if clean_name and (
                st_upper in ("SUSPENDED", "UNAVAILABLE")
                or any(kw in snip_str for kw in ("凍結", "存在しない", "存在しません", "削除済み"))
                or any(kw in snip_lower for kw in ("suspended", "doesn't exist", "doesn’t exist"))
            ):
                cursor.execute("""
                    INSERT OR REPLACE INTO unavailable_users (username_key, reason, created_at)
                    VALUES (?, ?, datetime('now', 'localtime'))
                """, (clean_name.lower(), f"{status}: {snip_str}"[:120]))

            conn.commit()

    def record_sent_message_text(self, account_id: str, action_type: str, sent_text: str, keep_limit: int = 50):
        """直近送信文面の重複チェック用に、実際に送信成功した本文を記録（最新 keep_limit 件保持）"""
        body = str(sent_text or "").strip()
        if not body:
            return
        act = normalize_action_type(action_type or "DM")
        acc_key = (normalize_screen_name(account_id) or str(account_id or "").strip().lstrip("@")).lower()
        limit_n = max(10, int(keep_limit or 50))
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO recent_sent_texts (account_id, action_type, sent_text, created_at)
                VALUES (?, ?, ?, datetime('now', 'localtime'))
            """, (acc_key, act, body))
            cursor.execute("""
                DELETE FROM recent_sent_texts
                WHERE account_id = ? AND action_type = ?
                  AND id NOT IN (
                      SELECT id FROM recent_sent_texts
                      WHERE account_id = ? AND action_type = ?
                      ORDER BY id DESC
                      LIMIT ?
                  )
            """, (acc_key, act, acc_key, act, limit_n))
            conn.commit()

    def get_recent_sent_messages(self, account_id: str, action_type: str, limit: int = 20) -> list[str]:
        """指定アカウント・アクションの直近送信済み本文一覧（新しい順）を取得"""
        act = normalize_action_type(action_type or "DM")
        acc_key = (normalize_screen_name(account_id) or str(account_id or "").strip().lstrip("@")).lower()
        lim = max(1, int(limit or 20))
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT sent_text FROM recent_sent_texts
                WHERE account_id = ? AND action_type = ?
                ORDER BY id DESC
                LIMIT ?
            """, (acc_key, act, lim))
            return [str(row[0]).strip() for row in cursor.fetchall() if row and str(row[0] or "").strip()]

    def get_today_sent_count(self, account_id: str, action_type: str, source_type: str = "") -> int:
        """本日の成功送信数を取得（source_type='fixed'|'ai' 指定時は該当種別のみカウント）"""
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name:
            return 0
        placeholders = ",".join("?" for _ in self.SUCCESS_STATUSES)
        clean_acc = (normalize_screen_name(account_id) or str(account_id or "").strip().lstrip("@")).lower()
        src = str(source_type or "").strip().lower()
        with self._get_connection() as conn:
            cursor = conn.cursor()
            sql = f"""
                SELECT COUNT(*) FROM {table_name}
                WHERE substr(COALESCE(created_at, ''), 1, 10) = date('now', 'localtime')
                  AND status IN ({placeholders})
            """
            params = list(self.SUCCESS_STATUSES)
            if clean_acc:
                sql += " AND (COALESCE(account_id_used, '') = '' OR LTRIM(LOWER(account_id_used), '@') = ?)"
                params.append(clean_acc)
            if src in ("fixed", "ai"):
                sql += " AND LOWER(COALESCE(source_type, 'fixed')) = ?"
                params.append(src)
            cursor.execute(sql, params)
            row = cursor.fetchone()
            return int(row[0] or 0) if row else 0

    def has_replied_incoming_dm(self, convo_key: str) -> bool:
        """受信DM自動返信で既に同じメッセージ/会話状態に返信済みか確認"""
        key = str(convo_key or "").strip().lower()
        if not key:
            return False
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                "SELECT 1 FROM incoming_dm_replies WHERE LOWER(conversation_key) = ? LIMIT 1",
                (key,),
            )
            return cursor.fetchone() is not None

    def record_incoming_dm_reply(
        self,
        convo_key: str,
        partner_screen_name: str = "",
        convo_url: str = "",
        incoming_text: str = "",
        reply_text: str = "",
        source_type: str = "fixed",
        status: str = "SUCCESS",
    ):
        """受信DMへの自動返信履歴を記録"""
        key = str(convo_key or "").strip().lower()
        if not key:
            return
        src = str(source_type or "fixed").strip().lower()
        if src not in ("fixed", "ai"):
            src = "fixed"
        clean_partner = normalize_screen_name(partner_screen_name) or str(partner_screen_name or "").strip().lstrip("@")
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO incoming_dm_replies
                (conversation_key, partner_screen_name, convo_url, last_incoming_text, reply_text, source_type, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, datetime('now', 'localtime'))
                ON CONFLICT(conversation_key)
                DO UPDATE SET
                    partner_screen_name = excluded.partner_screen_name,
                    convo_url = excluded.convo_url,
                    last_incoming_text = excluded.last_incoming_text,
                    reply_text = excluded.reply_text,
                    source_type = excluded.source_type,
                    status = excluded.status,
                    created_at = datetime('now', 'localtime')
            """, (key, clean_partner, str(convo_url or "").strip(), str(incoming_text or "")[:500], str(reply_text or "")[:500], src, str(status or "SUCCESS")))
            conn.commit()

    def has_replied_incoming_mention(self, target_url: str = "", tweet_id: str = "") -> bool:
        """受信リプ自動返信で既に該当メンションポストへ返信済みか確認"""
        norm_url, tid = normalize_tweet_url_and_id(target_url)
        eff_tid = str(tweet_id or tid or "").strip()
        if not norm_url and not eff_tid:
            return False
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if eff_tid and norm_url:
                cursor.execute(
                    "SELECT 1 FROM incoming_mention_replies WHERE tweet_id = ? OR LOWER(target_key) = ? LIMIT 1",
                    (eff_tid, norm_url.lower()),
                )
            elif eff_tid:
                cursor.execute("SELECT 1 FROM incoming_mention_replies WHERE tweet_id = ? LIMIT 1", (eff_tid,))
            else:
                cursor.execute("SELECT 1 FROM incoming_mention_replies WHERE LOWER(target_key) = ? LIMIT 1", (norm_url.lower(),))
            return cursor.fetchone() is not None

    def record_incoming_mention_reply(
        self,
        target_url: str = "",
        tweet_id: str = "",
        target_screen_name: str = "",
        incoming_text: str = "",
        reply_text: str = "",
        source_type: str = "fixed",
        status: str = "SUCCESS",
    ):
        """受信リプ（メンション）への自動返信履歴を記録"""
        norm_url, tid = normalize_tweet_url_and_id(target_url)
        eff_tid = str(tweet_id or tid or "").strip()
        t_key = (norm_url or f"mention:{eff_tid}").strip().lower()
        if not t_key or t_key == "mention:":
            return
        src = str(source_type or "fixed").strip().lower()
        if src not in ("fixed", "ai"):
            src = "fixed"
        clean_target = normalize_screen_name(target_screen_name) or str(target_screen_name or "").strip().lstrip("@")
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO incoming_mention_replies
                (target_key, tweet_id, target_screen_name, target_url, incoming_text, reply_text, source_type, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, datetime('now', 'localtime'))
                ON CONFLICT(target_key)
                DO UPDATE SET
                    tweet_id = excluded.tweet_id,
                    target_screen_name = excluded.target_screen_name,
                    target_url = excluded.target_url,
                    incoming_text = excluded.incoming_text,
                    reply_text = excluded.reply_text,
                    source_type = excluded.source_type,
                    status = excluded.status,
                    created_at = datetime('now', 'localtime')
            """, (t_key, eff_tid, clean_target, norm_url or str(target_url or ""), str(incoming_text or "")[:500], str(reply_text or "")[:500], src, str(status or "SUCCESS")))
            conn.commit()

    def get_today_incoming_reply_count(self, kind: str, source_type: str = "") -> int:
        """受信DM返信 / 受信リプ返信の本日の送信成功件数を取得"""
        tbl = "incoming_dm_replies" if str(kind or "").strip().lower() == "dm" else "incoming_mention_replies"
        placeholders = ",".join("?" for _ in self.SUCCESS_STATUSES)
        src = str(source_type or "").strip().lower()
        with self._get_connection() as conn:
            cursor = conn.cursor()
            sql = f"""
                SELECT COUNT(*) FROM {tbl}
                WHERE substr(COALESCE(created_at, ''), 1, 10) = date('now', 'localtime')
                  AND status IN ({placeholders})
            """
            params = list(self.SUCCESS_STATUSES)
            if src in ("fixed", "ai"):
                sql += " AND LOWER(COALESCE(source_type, 'fixed')) = ?"
                params.append(src)
            cursor.execute(sql, params)
            row = cursor.fetchone()
            return int(row[0] or 0) if row else 0

    def fetch_history(self, action_filter: str = "ALL", limit: int = 300) -> list[dict]:
        """GUI・管理用に履歴レコード一覧を取得（アクション絞込対応）"""
        f_act = str(action_filter or "ALL").strip().upper()
        if f_act != "ALL":
            f_act = normalize_action_type(f_act)

        target_tables = (
            [(act, tbl) for act, tbl in self.ACTION_TABLE_MAP.items() if f_act == "ALL" or act == f_act]
        )
        rows_out = []
        with self._get_connection() as conn:
            cursor = conn.cursor()
            for act, tbl in target_tables:
                try:
                    cursor.execute(f"""
                        SELECT id, target_key, target_screen_name, target_url, account_id_used, action_type, status, created_at, snippet
                        FROM {tbl}
                        ORDER BY id DESC
                        LIMIT ?
                    """, (limit,))
                    for r in cursor.fetchall():
                        rows_out.append({
                            "id": r[0],
                            "target_key": r[1] or "",
                            "target_screen_name": r[2] or "",
                            "target_url": r[3] or "",
                            "account_id_used": r[4] or "",
                            "action_type": r[5] or act,
                            "status": r[6] or "",
                            "created_at": r[7] or "",
                            "snippet": r[8] or "",
                            "db_path": self.db_path,
                        })
                except Exception:
                    pass

        rows_out.sort(key=lambda x: (str(x.get("created_at", "")), int(x.get("id", 0))), reverse=True)
        return rows_out[:limit]

    def delete_record(self, action_type: str, record_id: int) -> bool:
        """指定アクションテーブルから特定IDの履歴を削除"""
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name:
            return False
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT target_screen_name FROM {table_name} WHERE id = ?", (int(record_id),))
            row = cursor.fetchone()
            cursor.execute(f"DELETE FROM {table_name} WHERE id = ?", (int(record_id),))
            deleted = cursor.rowcount > 0
            if deleted and row and row[0]:
                cn = normalize_screen_name(row[0]).lower()
                if cn:
                    cursor.execute("DELETE FROM unavailable_users WHERE LOWER(username_key) = ?", (cn,))
            conn.commit()
            return deleted

    def get_meta(self, key: str, default: str = "") -> str:
        """db_metaテーブルから永続設定/直近実行履歴を取得（アプリ再起動後も保持）"""
        if not key:
            return default
        try:
            with self._get_connection() as conn:
                cursor = conn.cursor()
                cursor.execute("SELECT value FROM db_meta WHERE key = ?", (str(key),))
                row = cursor.fetchone()
                if row and row[0] is not None:
                    return str(row[0])
        except Exception:
            pass
        return default

    def set_meta(self, key: str, value: str) -> bool:
        """db_metaテーブルへ永続設定/直近実行履歴を保存（アプリ再起動後も保持）"""
        if not key:
            return False
        try:
            with self._get_connection() as conn:
                cursor = conn.cursor()
                cursor.execute(
                    """
                    INSERT INTO db_meta (key, value) VALUES (?, ?)
                    ON CONFLICT(key) DO UPDATE SET value = excluded.value
                    """,
                    (str(key), str(value or "")),
                )
                conn.commit()
                return True
        except Exception:
            return False

    def get_meta_json(self, key: str, default=None):
        raw = self.get_meta(key, "")
        if not raw:
            return default
        try:
            return json.loads(raw)
        except Exception:
            return default

    def set_meta_json(self, key: str, value) -> bool:
        try:
            return self.set_meta(key, json.dumps(value, ensure_ascii=False))
        except Exception:
            return False

    def get_meta_history_list(self, key: str) -> list[str]:
        val = self.get_meta_json(key, default=[])
        if not isinstance(val, list):
            return []
        return [str(x).strip() for x in val if x is not None and str(x).strip()]

    def record_meta_history_item(self, key: str, item_val: str, max_len: int = 120, max_items: int = None) -> bool:
        """URL・検索キーワード・トピック等の使用履歴をLRU順序（古い順→最新が末尾）で永続記録"""
        eff_max = int(max_items) if max_items is not None else int(max_len or 120)
        clean_v = str(item_val or "").strip()
        if not key or not clean_v:
            return False
        norm_v = clean_v.rstrip("/").lower()
        cur = self.get_meta_history_list(key)
        filtered = [x for x in cur if str(x).strip().rstrip("/").lower() != norm_v]
        filtered.append(clean_v)
        if eff_max > 0 and len(filtered) > eff_max:
            filtered = filtered[-eff_max:]
        return self.set_meta_json(key, filtered)

    def clear_cursor_meta(self) -> int:
        """URL・検索キーワード・親ホップ・テンプレートの巡回カーソル履歴をリセット"""
        try:
            with self._get_connection() as conn:
                cursor = conn.cursor()
                cursor.execute(
                    "DELETE FROM db_meta WHERE key LIKE 'last_used_%' OR key LIKE 'used_queue_%' OR key LIKE 'history_%' OR key LIKE 'url_reply_hop_state_%'"
                )
                cnt = cursor.rowcount if cursor.rowcount is not None and cursor.rowcount >= 0 else 0
                conn.commit()
                return cnt
        except Exception:
            return 0

    def clear_url_reply_hop_state(self) -> int:
        """URLリスト(リプライ)の親ホップ/キュー状態キャッシュを削除して最新Excel基準で再探索させる"""
        try:
            with self._get_connection() as conn:
                cursor = conn.cursor()
                cursor.execute("DELETE FROM db_meta WHERE key LIKE 'url_reply_hop_state_%'")
                cnt = cursor.rowcount if cursor.rowcount is not None and cursor.rowcount >= 0 else 0
                conn.commit()
                return cnt
        except Exception:
            return 0

    def prune_cursor_meta_against_excel(
        self,
        keywords_by_kind: dict = None,
        reply_urls_by_kind: dict = None,
        follow_urls_by_kind: dict = None,
    ) -> int:
        """
        Excel側から削除・切り抜き・移動された検索キーワードやURLをDB履歴/直近使用記録から即時除去する。
        最新のExcelに存在する候補のみを残す。
        """
        removed = 0

        def _norm(val: str) -> str:
            return str(val or "").strip().rstrip("/").lower()

        def _prune_pair(kind: str, valid_raw: list[str], meta_prefix: str, hist_prefix: str):
            nonlocal removed
            valid_set = {_norm(v) for v in (valid_raw or []) if _norm(v)}
            m_key = f"{meta_prefix}_{kind}"
            h_key = f"{hist_prefix}_{kind}"

            cur_last = self.get_meta(m_key, "")
            if cur_last and _norm(cur_last) not in valid_set:
                self.set_meta(m_key, "")
                removed += 1

            cur_hist = self.get_meta_history_list(h_key)
            if cur_hist:
                kept = [x for x in cur_hist if _norm(x) in valid_set]
                if len(kept) != len(cur_hist):
                    removed += (len(cur_hist) - len(kept))
                    self.set_meta_json(h_key, kept)

        try:
            for k in ("dm", "reply", "quote", "default"):
                if isinstance(keywords_by_kind, dict) and k in keywords_by_kind:
                    kw_vals = [
                        str(item.get("keyword") or "").strip() if isinstance(item, dict) else str(item or "").strip()
                        for item in (keywords_by_kind.get(k) or [])
                    ]
                    _prune_pair(k, kw_vals, "last_used_search_keyword", "history_search_keyword")
                if isinstance(reply_urls_by_kind, dict) and k in reply_urls_by_kind:
                    _prune_pair(k, list(reply_urls_by_kind.get(k) or []), "last_used_reply_url", "history_reply_url")
                if isinstance(follow_urls_by_kind, dict) and k in follow_urls_by_kind:
                    _prune_pair(k, list(follow_urls_by_kind.get(k) or []), "last_used_follow_url", "history_follow_url")
        except Exception:
            pass
        return removed

    @staticmethod
    def list_account_dbs(base_dir: str) -> list[str]:
        """dbフォルダ内の全アカウントDBファイル一覧を取得"""
        db_dir = get_db_dir(base_dir)
        if not os.path.exists(db_dir):
            return []
        files = []
        for f in os.listdir(db_dir):
            if f.lower().endswith(".db"):
                files.append(os.path.join(db_dir, f))
        return sorted(files)

    # ================================================================
    # 自動削除・自動解除キュー管理 (auto_delete_queue)
    # ================================================================
    AUTO_DELETE_ACTIONS = {"FOLLOW", "LIKE", "REPLY", "QUOTE"}

    def _build_auto_delete_target_identity(
        self,
        action_type: str,
        target_screen_name: str,
        target_url: str = "",
        own_post_url: str = "",
    ) -> tuple[str, str, str, str, str, str, str]:
        act = normalize_action_type(action_type)
        norm_url, tweet_id = normalize_tweet_url_and_id(target_url)
        if not norm_url and "/status/" in str(target_screen_name or ""):
            norm_url, tweet_id = normalize_tweet_url_and_id(target_screen_name)
        norm_own_url, own_tweet_id = normalize_tweet_url_and_id(own_post_url)
        clean_name = normalize_screen_name(target_screen_name) or normalize_screen_name(norm_url)

        if act == "FOLLOW":
            target_key = clean_name.lower()
            stored_url = norm_url or (f"https://x.com/{clean_name}" if clean_name else "")
            stored_tid = tweet_id
        else:
            if norm_url and tweet_id:
                target_key = norm_url.lower()
                stored_url = norm_url
                stored_tid = tweet_id
            elif norm_own_url and own_tweet_id:
                target_key = norm_own_url.lower()
                stored_url = norm_own_url
                stored_tid = own_tweet_id
            else:
                target_key = f"https://x.com/{clean_name.lower()}" if clean_name else ""
                stored_url = f"https://x.com/{clean_name}" if clean_name else ""
                stored_tid = ""
        return act, target_key, clean_name, stored_url, stored_tid, norm_own_url, own_tweet_id

    def enqueue_auto_delete(
        self,
        action_type: str,
        target_screen_name: str,
        account_id: str,
        min_seconds: float,
        max_seconds: float,
        target_url: str = "",
        own_post_url: str = "",
        snippet: str = "",
        executed_at: float = None,
    ) -> dict | None:
        """ツールが実際に成功(SUCCESS)させたアクションのみをランダム遅延付きで自動削除キューへ登録"""
        act, target_key, clean_name, stored_url, stored_tid, norm_own_url, own_tweet_id = (
            self._build_auto_delete_target_identity(action_type, target_screen_name, target_url, own_post_url)
        )
        if act not in self.AUTO_DELETE_ACTIONS or not target_key:
            return None

        lo = max(0.0, float(min_seconds))
        hi = max(0.0, float(max_seconds))
        if lo > hi:
            lo, hi = hi, lo
        delay_sec = round(random.uniform(lo, hi), 2)
        exec_ts = float(executed_at) if executed_at is not None else time.time()
        sched_ts = exec_ts + delay_sec

        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                INSERT INTO auto_delete_queue (
                    action_type, target_key, target_screen_name, target_url, tweet_id,
                    own_post_url, own_tweet_id, account_id_used, snippet,
                    executed_at, delete_after_seconds, scheduled_delete_at,
                    status, attempts, last_error, deleted_at, created_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING', 0, '', 0, datetime('now', 'localtime'))
                ON CONFLICT(action_type, target_key)
                DO UPDATE SET
                    target_screen_name = excluded.target_screen_name,
                    target_url = excluded.target_url,
                    tweet_id = excluded.tweet_id,
                    own_post_url = CASE WHEN excluded.own_post_url != '' THEN excluded.own_post_url ELSE auto_delete_queue.own_post_url END,
                    own_tweet_id = CASE WHEN excluded.own_tweet_id != '' THEN excluded.own_tweet_id ELSE auto_delete_queue.own_tweet_id END,
                    account_id_used = excluded.account_id_used,
                    snippet = CASE WHEN excluded.snippet != '' THEN excluded.snippet ELSE auto_delete_queue.snippet END,
                    executed_at = excluded.executed_at,
                    delete_after_seconds = excluded.delete_after_seconds,
                    scheduled_delete_at = excluded.scheduled_delete_at,
                    status = 'PENDING',
                    attempts = 0,
                    last_error = '',
                    deleted_at = 0
                """,
                (
                    act, target_key, clean_name, stored_url, stored_tid,
                    norm_own_url, own_tweet_id, str(account_id or ""), str(snippet or "")[:200],
                    exec_ts, delay_sec, sched_ts,
                ),
            )
            conn.commit()

        return {
            "action_type": act,
            "target_key": target_key,
            "target_screen_name": clean_name,
            "target_url": stored_url,
            "own_post_url": norm_own_url,
            "executed_at": exec_ts,
            "delay_seconds": delay_sec,
            "scheduled_delete_at": sched_ts,
        }

    def sync_pending_auto_delete_schedules(self, auto_delete_cfg: dict) -> int:
        """
        Excel側で遅延時間が変更された場合、現在待機中(PENDING)かつ範囲外になった
        アイテムの予定時刻を新しい [min_seconds, max_seconds] に合わせて再計算する。
        """
        if not isinstance(auto_delete_cfg, dict):
            return 0
        updated = 0
        key_map = {"follow": "FOLLOW", "like": "LIKE", "reply": "REPLY", "quote": "QUOTE"}
        with self._get_connection() as conn:
            cursor = conn.cursor()
            for cfg_key, db_act in key_map.items():
                item_cfg = auto_delete_cfg.get(cfg_key) or {}
                if not item_cfg.get("enabled"):
                    continue
                lo = max(0.0, float(item_cfg.get("min_seconds", 0.0)))
                hi = max(lo, float(item_cfg.get("max_seconds", lo)))
                cursor.execute(
                    """
                    SELECT id, executed_at, delete_after_seconds
                    FROM auto_delete_queue
                    WHERE action_type = ? AND status = 'PENDING'
                    """,
                    (db_act,),
                )
                for q_id, exec_ts, cur_delay in cursor.fetchall():
                    cur_d = float(cur_delay or 0.0)
                    if cur_d < lo - 0.5 or cur_d > hi + 0.5:
                        new_delay = round(random.uniform(lo, hi), 2)
                        new_sched = float(exec_ts or time.time()) + new_delay
                        cursor.execute(
                            """
                            UPDATE auto_delete_queue
                            SET delete_after_seconds = ?, scheduled_delete_at = ?
                            WHERE id = ?
                            """,
                            (new_delay, new_sched, q_id),
                        )
                        updated += 1
            if updated > 0:
                conn.commit()
        return updated

    def get_due_auto_delete_tasks(self, action_type: str = "", now_ts: float = None, limit: int = 0) -> list[dict]:
        """指定時刻時点で削除予定時刻が到来している PENDING レコード一覧を取得"""
        now = float(now_ts) if now_ts is not None else time.time()
        params = [now]
        where_extra = ""
        if action_type:
            act = normalize_action_type(action_type)
            where_extra = " AND action_type = ?"
            params.append(act)
        limit_sql = ""
        if int(limit or 0) > 0:
            limit_sql = " LIMIT ?"
            params.append(int(limit))

        rows_out = []
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                f"""
                SELECT id, action_type, target_key, target_screen_name, target_url, tweet_id,
                       own_post_url, own_tweet_id, account_id_used, snippet,
                       executed_at, delete_after_seconds, scheduled_delete_at,
                       status, attempts, last_error, deleted_at, created_at
                FROM auto_delete_queue
                WHERE status = 'PENDING' AND scheduled_delete_at <= ?{where_extra}
                ORDER BY scheduled_delete_at ASC, id ASC{limit_sql}
                """,
                tuple(params),
            )
            for r in cursor.fetchall():
                rows_out.append({
                    "id": r[0],
                    "action_type": r[1],
                    "target_key": r[2],
                    "target_screen_name": r[3],
                    "target_url": r[4],
                    "tweet_id": r[5],
                    "own_post_url": r[6],
                    "own_tweet_id": r[7],
                    "account_id_used": r[8],
                    "snippet": r[9],
                    "executed_at": r[10],
                    "delete_after_seconds": r[11],
                    "scheduled_delete_at": r[12],
                    "status": r[13],
                    "attempts": r[14],
                    "last_error": r[15],
                    "deleted_at": r[16],
                    "created_at": r[17],
                })
        return rows_out

    def get_earliest_pending_delete_ts(self, enabled_actions: list[str] = None) -> float | None:
        """有効な自動削除対象アクションの中で最も早い予定時刻(Unix秒)を返す"""
        if enabled_actions is not None:
            acts = [normalize_action_type(a) for a in enabled_actions if a]
            if not acts:
                return None
            placeholders = ",".join("?" for _ in acts)
            sql = f"SELECT MIN(scheduled_delete_at) FROM auto_delete_queue WHERE status = 'PENDING' AND action_type IN ({placeholders})"
            params = tuple(acts)
        else:
            sql = "SELECT MIN(scheduled_delete_at) FROM auto_delete_queue WHERE status = 'PENDING'"
            params = ()

        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(sql, params)
            row = cursor.fetchone()
            if row and row[0] is not None:
                return float(row[0])
        return None

    def count_pending_auto_deletes(self, action_type: str = "") -> int:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if action_type:
                act = normalize_action_type(action_type)
                cursor.execute("SELECT COUNT(*) FROM auto_delete_queue WHERE status = 'PENDING' AND action_type = ?", (act,))
            else:
                cursor.execute("SELECT COUNT(*) FROM auto_delete_queue WHERE status = 'PENDING'")
            row = cursor.fetchone()
            return int(row[0] or 0) if row else 0

    def mark_auto_delete_result(
        self,
        queue_id: int,
        new_status: str,
        error_msg: str = "",
        retry_delay_sec: float = 300.0,
        max_attempts: int = 5,
    ):
        """自動削除・解除の実行結果を更新（一時失敗はリトライ予約、上限到達または完了時は確定）"""
        st = str(new_status or "").strip().upper()
        now_ts = time.time()
        err = str(error_msg or "")[:200]
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if st in ("DELETED", "ALREADY_REMOVED", "CANCELLED"):
                cursor.execute(
                    """
                    UPDATE auto_delete_queue
                    SET status = ?, attempts = attempts + 1, last_error = ?, deleted_at = ?
                    WHERE id = ?
                    """,
                    (st, err, now_ts, int(queue_id)),
                )
            else:
                cursor.execute("SELECT attempts FROM auto_delete_queue WHERE id = ?", (int(queue_id),))
                row = cursor.fetchone()
                cur_att = int(row[0] or 0) if row else 0
                next_att = cur_att + 1
                if next_att >= max(1, int(max_attempts)):
                    cursor.execute(
                        """
                        UPDATE auto_delete_queue
                        SET status = 'FAILED', attempts = ?, last_error = ?
                        WHERE id = ?
                        """,
                        (next_att, err, int(queue_id)),
                    )
                else:
                    next_sched = now_ts + max(30.0, float(retry_delay_sec))
                    cursor.execute(
                        """
                        UPDATE auto_delete_queue
                        SET status = 'PENDING', attempts = ?, last_error = ?, scheduled_delete_at = ?
                        WHERE id = ?
                        """,
                        (next_att, err, next_sched, int(queue_id)),
                    )
            conn.commit()

    def mark_history_auto_delete_scheduled(
        self, action_type: str, target_key: str, scheduled_ts: float, is_unlink: bool = False
    ) -> bool:
        """命令実行時点で *_history テーブルの snippet に削除/解除予定時刻タグを記録"""
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name or not target_key:
            return False
        sched_label = datetime.fromtimestamp(float(scheduled_ts)).strftime("%m/%d %H:%M")
        tag = f"[{'解除予定' if is_unlink else '削除予定'} {sched_label}]"
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT id, snippet FROM {table_name} WHERE LOWER(target_key) = ?", (str(target_key).lower(),))
            row = cursor.fetchone()
            if not row:
                return False
            rec_id, old_snip = row[0], str(row[1] or "")
            cleaned = re.sub(r'^\[(?:解除予定|削除予定)\s+[^\]]+\]\s*', '', old_snip).strip()
            new_snip = f"{tag} {cleaned}".strip() if cleaned else tag
            cursor.execute(f"UPDATE {table_name} SET snippet = ? WHERE id = ?", (new_snip[:200], rec_id))
            conn.commit()
            return True

    def mark_history_auto_deleted(self, action_type: str, target_key: str, tag: str = "[自動削除済]") -> bool:
        """
        *_history テーブルの重複防止ステータス(SUCCESS等)やレコード自体は維持したまま、
        snippet に自動削除・解除済みタグを追記する（同じ相手・投稿への再実行を確実に防ぐため）。
        """
        act = normalize_action_type(action_type)
        table_name = self.ACTION_TABLE_MAP.get(act)
        if not table_name or not target_key:
            return False
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT id, snippet FROM {table_name} WHERE LOWER(target_key) = ?", (str(target_key).lower(),))
            row = cursor.fetchone()
            if not row:
                return False
            rec_id, old_snip = row[0], str(row[1] or "")
            if tag not in old_snip:
                cleaned = re.sub(r'^\[(?:解除予定|削除予定)\s+[^\]]+\]\s*', '', old_snip).strip()
                new_snip = f"{tag} {cleaned}".strip() if cleaned else tag
                cursor.execute(f"UPDATE {table_name} SET snippet = ? WHERE id = ?", (new_snip[:200], rec_id))
                conn.commit()
            return True

    def fetch_auto_delete_queue(self, status_filter: str = "ALL", limit: int = 200) -> list[dict]:
        """自動削除キュー一覧を取得（管理・デバッグ用）"""
        sf = str(status_filter or "ALL").strip().upper()
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if sf != "ALL":
                cursor.execute(
                    """
                    SELECT id, action_type, target_key, target_screen_name, target_url, own_post_url,
                           executed_at, delete_after_seconds, scheduled_delete_at, status, attempts, last_error, deleted_at
                    FROM auto_delete_queue
                    WHERE status = ?
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    (sf, int(limit)),
                )
            else:
                cursor.execute(
                    """
                    SELECT id, action_type, target_key, target_screen_name, target_url, own_post_url,
                           executed_at, delete_after_seconds, scheduled_delete_at, status, attempts, last_error, deleted_at
                    FROM auto_delete_queue
                    ORDER BY id DESC
                    LIMIT ?
                    """,
                    (int(limit),),
                )
            out = []
            for r in cursor.fetchall():
                out.append({
                    "id": r[0],
                    "action_type": r[1],
                    "target_key": r[2],
                    "target_screen_name": r[3],
                    "target_url": r[4],
                    "own_post_url": r[5],
                    "executed_at": r[6],
                    "delete_after_seconds": r[7],
                    "scheduled_delete_at": r[8],
                    "status": r[9],
                    "attempts": r[10],
                    "last_error": r[11],
                    "deleted_at": r[12],
                })
            return out

    def fetch_pending_auto_delete_summary(self, limit: int = 50) -> list[dict]:
        """待機中(PENDING)の自動削除・解除対象を削除予定時刻の早い順に取得"""
        rows_out = []
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(
                """
                SELECT id, action_type, target_key, target_screen_name, target_url, own_post_url,
                       executed_at, delete_after_seconds, scheduled_delete_at, attempts
                FROM auto_delete_queue
                WHERE status = 'PENDING'
                ORDER BY scheduled_delete_at ASC, id ASC
                LIMIT ?
                """,
                (max(1, int(limit or 50)),),
            )
            for r in cursor.fetchall():
                rows_out.append({
                    "id": r[0],
                    "action_type": r[1],
                    "target_key": r[2],
                    "target_screen_name": r[3],
                    "target_url": r[4],
                    "own_post_url": r[5],
                    "executed_at": float(r[6] or 0.0),
                    "delete_after_seconds": float(r[7] or 0.0),
                    "scheduled_delete_at": float(r[8] or 0.0),
                    "attempts": int(r[9] or 0),
                })
        return rows_out

    def reset_pending_auto_delete_waits(self, now_ts: float = None, action_type: str = "") -> int:
        """待機中(PENDING)の削除対象自体は保持したまま、削除待機時間だけを0秒（即時期限到来）へリセット"""
        now = float(now_ts) if now_ts is not None else time.time()
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if action_type:
                act = normalize_action_type(action_type)
                cursor.execute(
                    """
                    UPDATE auto_delete_queue
                    SET delete_after_seconds = 0, scheduled_delete_at = ?
                    WHERE status = 'PENDING' AND action_type = ?
                    """,
                    (now, act),
                )
            else:
                cursor.execute(
                    """
                    UPDATE auto_delete_queue
                    SET delete_after_seconds = 0, scheduled_delete_at = ?
                    WHERE status = 'PENDING'
                    """,
                    (now,),
                )
            cnt = cursor.rowcount if cursor.rowcount is not None and cursor.rowcount >= 0 else 0
            conn.commit()
            return cnt

    def clear_pending_auto_delete_targets(self, action_type: str = "") -> int:
        """待機中(PENDING)の自動削除・解除対象キューをキャンセル（対象クリア）する"""
        with self._get_connection() as conn:
            cursor = conn.cursor()
            if action_type:
                act = normalize_action_type(action_type)
                cursor.execute(
                    "UPDATE auto_delete_queue SET status = 'CANCELLED', last_error = '手動リセット取消' WHERE status = 'PENDING' AND action_type = ?",
                    (act,),
                )
            else:
                cursor.execute(
                    "UPDATE auto_delete_queue SET status = 'CANCELLED', last_error = '手動リセット取消' WHERE status = 'PENDING'"
                )
            cnt = cursor.rowcount if cursor.rowcount is not None and cursor.rowcount >= 0 else 0
            conn.commit()
            return cnt


def load_launcher_prefs(base_dir: str) -> dict:
    """GUIランチャーのユーザー設定（低スペPC超軽量モード・検知対策トグル等）を読込"""
    db_dir = get_db_dir(base_dir)
    pref_file = os.path.join(db_dir, "launcher_prefs.json")
    defaults = {
        "low_spec_mode": False,
        "max_concurrent": 1,
        "show_browser": True,
        "simultaneous_guard": True,
        "startup_warmup_mode": "always",
        "stealth_env_guard": True,
        "auto_recover_enabled": True,
        "freeze_timeout_sec": 300,
    }
    if os.path.exists(pref_file):
        try:
            with open(pref_file, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    defaults.update(data)
        except Exception:
            pass
    return defaults


def save_launcher_prefs(base_dir: str, prefs: dict) -> bool:
    """GUIランチャーのユーザー設定を保存"""
    db_dir = get_db_dir(base_dir)
    pref_file = os.path.join(db_dir, "launcher_prefs.json")
    try:
        current = load_launcher_prefs(base_dir)
        if isinstance(prefs, dict):
            current.update(prefs)
        tmp_file = pref_file + ".tmp"
        with open(tmp_file, "w", encoding="utf-8") as f:
            json.dump(current, f, ensure_ascii=False, indent=2)
        os.replace(tmp_file, pref_file)
        return True
    except Exception:
        return False


class AccountHealthManager:
    """
    アカウント健全性・サーキットブレーカー管理 (dbフォルダ/account_health.json)
    - 凍結・ロック・連続ログイン失敗/致命的エラー発生時に該当アカウントのみ自動一時休止し、
      他の正常アカウントの稼働を止めずに安全運用を継続する。
    """

    def __init__(self, base_dir: str):
        self.base_dir = base_dir
        self.db_dir = get_db_dir(base_dir)
        self.health_file = os.path.join(self.db_dir, "account_health.json")
        self._lock = threading.Lock()

    def _normalize_key(self, account_id: str) -> str:
        clean = normalize_screen_name(account_id)
        key = (clean or str(account_id or "")).strip().lstrip("@").lower()
        return key

    def _read_all_unlocked(self) -> dict:
        if not os.path.exists(self.health_file):
            return {}
        try:
            with open(self.health_file, "r", encoding="utf-8") as f:
                data = json.load(f)
                return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _write_all_unlocked(self, data: dict) -> bool:
        try:
            os.makedirs(self.db_dir, exist_ok=True)
            tmp_file = self.health_file + ".tmp"
            with open(tmp_file, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            os.replace(tmp_file, self.health_file)
            return True
        except Exception:
            return False

    def get_all_health(self) -> dict:
        with self._lock:
            return dict(self._read_all_unlocked())

    def is_paused(self, account_id: str, now_ts: float = None) -> tuple[bool, dict]:
        """アカウントが現在自動一時休止中か判定。期限切れの場合は自動解除する。"""
        key = self._normalize_key(account_id)
        if not key:
            return False, {}
        now = time.time() if now_ts is None else float(now_ts)
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            paused_until = float(info.get("paused_until") or 0.0)
            if paused_until > now:
                return True, info
            if paused_until > 0.0 and paused_until <= now:
                info["paused_until"] = 0.0
                info["pause_reason"] = ""
                info["consecutive_failures"] = 0
                data[key] = info
                self._write_all_unlocked(data)
            return False, info

    def record_success(self, account_id: str):
        """ログインおよび実行成功時に失敗カウントと休止状態をリセット"""
        key = self._normalize_key(account_id)
        if not key:
            return
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            info["account_id"] = normalize_screen_name(account_id) or key
            info["consecutive_failures"] = 0
            info["paused_until"] = 0.0
            info["pause_reason"] = ""
            info["last_success_at"] = now_str
            data[key] = info
            self._write_all_unlocked(data)

    def record_failure(
        self,
        account_id: str,
        reason: str = "エラー",
        pause_hours: float = 2.0,
        immediate_pause: bool = False,
        threshold: int = 3,
    ) -> dict:
        """
        失敗を記録し、重大異常(凍結/ロック等)または連続失敗閾値到達で自動一時休止を設定。
        戻り値辞書には newly_paused, paused_until, consecutive_failures 等を含む。
        """
        key = self._normalize_key(account_id)
        if not key:
            return {"newly_paused": False}
        now = time.time()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            fails = int(info.get("consecutive_failures") or 0) + 1
            info["account_id"] = normalize_screen_name(account_id) or key
            info["consecutive_failures"] = fails
            info["last_error"] = str(reason or "エラー")[:200]
            info["last_error_at"] = now_str

            already_paused = float(info.get("paused_until") or 0.0) > now
            should_pause = immediate_pause or (fails >= max(1, int(threshold)))
            newly_paused = False
            if should_pause:
                pause_sec = max(60.0, float(pause_hours) * 3600.0)
                new_until = max(float(info.get("paused_until") or 0.0), now + pause_sec)
                if not already_paused:
                    newly_paused = True
                info["paused_until"] = new_until
                info["pause_reason"] = str(reason or "連続エラー")[:200]

            data[key] = info
            self._write_all_unlocked(data)
            out = dict(info)
            out["newly_paused"] = newly_paused
            return out

    def clear_pause(self, account_id: str) -> bool:
        """指定アカウントの一時休止を手動解除"""
        key = self._normalize_key(account_id)
        if not key:
            return False
        with self._lock:
            data = self._read_all_unlocked()
            if key not in data:
                return False
            info = dict(data[key] or {})
            info["consecutive_failures"] = 0
            info["paused_until"] = 0.0
            info["pause_reason"] = ""
            data[key] = info
            return self._write_all_unlocked(data)

    def clear_all_pauses(self) -> int:
        """全アカウントの一時休止を手動解除し、解除件数を返す"""
        with self._lock:
            data = self._read_all_unlocked()
            now = time.time()
            cleared = 0
            for key, raw_info in list(data.items()):
                info = dict(raw_info or {})
                if float(info.get("paused_until") or 0.0) > now or int(info.get("consecutive_failures") or 0) > 0:
                    info["consecutive_failures"] = 0
                    info["paused_until"] = 0.0
                    info["pause_reason"] = ""
                    data[key] = info
                    cleared += 1
            if cleared > 0:
                self._write_all_unlocked(data)
            return cleared

    def get_shadowban_state(
        self,
        account_id: str,
        cooldown_days_override: float = None,
        now_ts: float = None,
    ) -> tuple[bool, dict]:
        """
        指定アカウントが現在シャドウバン検知後の指定日数放置クールダウン中かを返す。
        cooldown_days_override が指定された場合、検知日時 + 指定日数 で期限を動的に再計算する。
        戻り値: (is_in_cooldown, info_dict)
        """
        key = self._normalize_key(account_id)
        if not key:
            return False, {}
        now = time.time() if now_ts is None else float(now_ts)
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            if not info.get("shadowban_active"):
                return False, info
            det_ts = float(info.get("shadowban_detected_at") or 0.0)
            if cooldown_days_override is not None and det_ts > 0.0:
                days = max(0.0, float(cooldown_days_override))
                eff_until = det_ts + days * 86400.0 if days > 0.0 else 0.0
            else:
                eff_until = float(info.get("shadowban_cooldown_until") or 0.0)
            info["effective_until"] = eff_until
            info["remaining_sec"] = max(0.0, eff_until - now)
            return (eff_until > now), info

    def set_shadowban_cooldown(
        self,
        account_id: str,
        cooldown_days: float = 7.0,
        detected_summary: str = "",
        appeal_posted: bool = False,
        deleted_count: int = 0,
    ) -> dict:
        """シャドウバン検知日時・指定放置日数・削除件数・復旧要請ポスト実施状況を永続保存"""
        key = self._normalize_key(account_id)
        if not key:
            return {}
        now = time.time()
        days = max(0.0, float(cooldown_days))
        until_ts = (now + days * 86400.0) if days > 0.0 else 0.0
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            info["account_id"] = normalize_screen_name(account_id) or key
            info["shadowban_active"] = True
            info["shadowban_detected_at"] = now
            info["shadowban_detected_at_str"] = now_str
            info["shadowban_cooldown_days"] = days
            info["shadowban_cooldown_until"] = until_ts
            info["shadowban_details"] = str(detected_summary or "シャドウバン検知")[:300]
            info["shadowban_deleted_count"] = int(deleted_count or 0)
            if appeal_posted:
                info["shadowban_appeal_posted_at"] = now_str
            data[key] = info
            self._write_all_unlocked(data)
            return dict(info)

    def clear_shadowban_state(self, account_id: str) -> bool:
        """再チェックでシャドウバン解除が確認された場合にシャドウバン状態を解除"""
        key = self._normalize_key(account_id)
        if not key:
            return False
        with self._lock:
            data = self._read_all_unlocked()
            info = dict(data.get(key) or {})
            if not info.get("shadowban_active") and not info.get("shadowban_cooldown_until"):
                return False
            info["shadowban_active"] = False
            info["shadowban_detected_at"] = 0.0
            info["shadowban_cooldown_until"] = 0.0
            info["shadowban_details"] = ""
            info["shadowban_cleared_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            data[key] = info
            return self._write_all_unlocked(data)


_RUNTIME_STATE_LOCK = threading.Lock()
RUNTIME_RECOVERY_FILENAME = "runtime_recovery_state.json"
WATCHDOG_HEARTBEAT_FILENAME = "watchdog_heartbeat.json"


def _atomic_write_json(target_path: str, payload: dict) -> bool:
    try:
        os.makedirs(os.path.dirname(target_path), exist_ok=True)
        tmp_path = f"{target_path}.tmp.{os.getpid()}.{threading.get_ident()}"
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp_path, target_path)
        return True
    except Exception:
        return False


def _safe_read_json(target_path: str) -> dict:
    if not target_path or not os.path.isfile(target_path):
        return {}
    try:
        with open(target_path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def load_runtime_recovery_state(base_dir: str) -> dict:
    """途中再開用の実行状態チェックポイント (account_ready_times / resume_cursors / active_account_id 等) を読込"""
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, RUNTIME_RECOVERY_FILENAME)
    with _RUNTIME_STATE_LOCK:
        return _safe_read_json(path)


def save_runtime_recovery_state(base_dir: str, state: dict, reset_guard_ts: float = None) -> bool:
    """
    途中再開用の実行状態チェックポイントを原子的書き込みで保存。
    reset_guard_ts が指定されている場合、GUI側で待機時間リセット(wait_reset_at > reset_guard_ts)が
    直前に実行されていたら古いメモリ上の待機時間で上書きしないよう保護する。
    """
    if not isinstance(state, dict):
        return False
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, RUNTIME_RECOVERY_FILENAME)
    with _RUNTIME_STATE_LOCK:
        cur = _safe_read_json(path)
        payload = dict(state)
        disk_wait_reset_at = float(cur.get("wait_reset_at") or 0.0)
        disk_del_reset_at = float(cur.get("delete_wait_reset_at") or 0.0)
        if disk_wait_reset_at > float(payload.get("wait_reset_at") or 0.0):
            payload["wait_reset_at"] = disk_wait_reset_at
        if disk_del_reset_at > float(payload.get("delete_wait_reset_at") or 0.0):
            payload["delete_wait_reset_at"] = disk_del_reset_at
        if reset_guard_ts is not None and disk_wait_reset_at > float(reset_guard_ts):
            payload["account_ready_times"] = cur.get("account_ready_times", {})
            payload["pending_waits"] = cur.get("pending_waits", {})
        payload["updated_at"] = time.time()
        return _atomic_write_json(path, payload)


def mark_runtime_clean_stop(base_dir: str, clear_cursors: bool = False) -> bool:
    """
    ユーザーの手動停止・アプリ終了時に clean_stopped=True を記録。
    デフォルトでは clear_cursors=False とし、再起動後も各待機時間・途中位置・URL/検索状態を確実に引き継ぐ。
    """
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, RUNTIME_RECOVERY_FILENAME)
    with _RUNTIME_STATE_LOCK:
        cur = _safe_read_json(path)
        cur["clean_stopped"] = True
        if clear_cursors:
            cur["active_account_id"] = ""
            cur["resume_cursors"] = {}
            cur["mode_progress"] = {}
        cur["updated_at"] = time.time()
        return _atomic_write_json(path, cur)


def reset_wait_times_state(
    base_dir: str,
    reset_account_waits: bool = True,
    reset_delete_waits: bool = True,
    reset_cursors: bool = False,
    reset_health_pauses: bool = False,
    clear_delete_targets: bool = False,
) -> dict:
    """
    GUIまたは運用側から「待機時間リセット」を実行し、保存済みの待機タイマーや削除待機を即時リセットする。
    """
    now_ts = time.time()
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, RUNTIME_RECOVERY_FILENAME)
    cleared_acc_waits = 0
    cleared_pending_waits = 0
    reset_del_waits = 0
    cleared_del_targets = 0
    cleared_cursor_meta = 0
    cleared_pauses = 0

    with _RUNTIME_STATE_LOCK:
        cur = _safe_read_json(path)
        if reset_account_waits:
            raw_ready = cur.get("account_ready_times") or {}
            if isinstance(raw_ready, dict):
                cleared_acc_waits = sum(1 for v in raw_ready.values() if isinstance(v, (int, float)) and float(v) > now_ts)
            raw_pw = cur.get("pending_waits") or {}
            if isinstance(raw_pw, dict):
                cleared_pending_waits = sum(1 for v in raw_pw.values() if isinstance(v, dict) and float(v.get("wake_at") or 0.0) > now_ts)
            cur["account_ready_times"] = {}
            cur["pending_waits"] = {}
            mp = cur.get("mode_progress") or {}
            if isinstance(mp, dict):
                for _acc_k, prog in mp.items():
                    if isinstance(prog, dict):
                        prog["batch_cooldown_pending"] = None
                        prog["skip_wait_pending"] = None
                        prog["target_wait_pending"] = False
            cur["wait_reset_at"] = now_ts

        if reset_delete_waits:
            cur["delete_wait_reset_at"] = now_ts

        if reset_cursors:
            cur["cycle_count"] = 0
            cur["active_account_id"] = ""
            cur["resume_cursors"] = {}
            cur["mode_progress"] = {}

        cur["updated_at"] = now_ts
        _atomic_write_json(path, cur)

    if reset_delete_waits or reset_cursors or clear_delete_targets:
        for db_path in DatabaseManager.list_account_dbs(base_dir):
            try:
                mgr = DatabaseManager(db_path)
                if clear_delete_targets:
                    cleared_del_targets += mgr.clear_pending_auto_delete_targets()
                elif reset_delete_waits:
                    reset_del_waits += mgr.reset_pending_auto_delete_waits(now_ts=now_ts)
                if reset_cursors:
                    cleared_cursor_meta += mgr.clear_cursor_meta()
            except Exception:
                pass

    if reset_health_pauses:
        try:
            cleared_pauses = AccountHealthManager(base_dir).clear_all_pauses()
        except Exception:
            cleared_pauses = 0

    return {
        "wait_reset_at": now_ts,
        "cleared_account_waits": cleared_acc_waits,
        "cleared_pending_waits": cleared_pending_waits,
        "reset_delete_waits": reset_del_waits,
        "cleared_delete_targets": cleared_del_targets,
        "cleared_cursors": bool(reset_cursors),
        "cleared_cursor_meta": cleared_cursor_meta,
        "cleared_pauses": cleared_pauses,
    }


def get_wait_status_summary(base_dir: str) -> dict:
    """現在ディスク上に保持されている各待機時間・削除待機・再開位置のサマリーを返す"""
    now_ts = time.time()
    rec = load_runtime_recovery_state(base_dir)
    ready_map = rec.get("account_ready_times") or {}
    pw_map = rec.get("pending_waits") or {}
    resume_cursors = rec.get("resume_cursors") or {}
    mode_progress = rec.get("mode_progress") or {}

    active_ready = {}
    if isinstance(ready_map, dict):
        for k, v in ready_map.items():
            if isinstance(v, (int, float)) and float(v) > now_ts:
                active_ready[str(k)] = float(v) - now_ts

    active_pending_waits = {}
    if isinstance(pw_map, dict):
        for k, v in pw_map.items():
            if isinstance(v, dict) and float(v.get("wake_at") or 0.0) > now_ts:
                active_pending_waits[str(k)] = {
                    "remaining_sec": float(v["wake_at"]) - now_ts,
                    "wait_kind": str(v.get("wait_kind") or "待機"),
                }

    del_total = 0
    del_due = 0
    del_waiting = 0
    earliest_del_rem = None
    next_del_sample = ""
    for db_path in DatabaseManager.list_account_dbs(base_dir):
        try:
            mgr = DatabaseManager(db_path)
            pend = mgr.fetch_pending_auto_delete_summary(limit=200)
            for row in pend:
                del_total += 1
                sched = float(row.get("scheduled_delete_at") or 0.0)
                rem = sched - now_ts
                if rem <= 0:
                    del_due += 1
                else:
                    del_waiting += 1
                    if earliest_del_rem is None or rem < earliest_del_rem:
                        earliest_del_rem = rem
                        next_del_sample = f"{row.get('action_type', '')}:@{row.get('target_screen_name', '')}"
        except Exception:
            pass

    paused_accounts = 0
    try:
        hm = AccountHealthManager(base_dir)
        for _k, info in (hm.get_all_health() or {}).items():
            if isinstance(info, dict) and float(info.get("paused_until") or 0.0) > now_ts:
                paused_accounts += 1
    except Exception:
        pass

    return {
        "cycle_count": int(rec.get("cycle_count") or 0),
        "active_account_waits": active_ready,
        "active_pending_waits": active_pending_waits,
        "delete_pending_total": del_total,
        "delete_due_now": del_due,
        "delete_waiting": del_waiting,
        "earliest_delete_remaining_sec": earliest_del_rem,
        "next_delete_sample": next_del_sample,
        "resume_cursor_count": len(resume_cursors) if isinstance(resume_cursors, dict) else 0,
        "mode_progress_count": len(mode_progress) if isinstance(mode_progress, dict) else 0,
        "paused_accounts": paused_accounts,
    }


def write_watchdog_heartbeat(base_dir: str, activity_ts: float, mode: str = "running", stage: str = "", pid: int = 0) -> bool:
    """子プロセス生存・処理進行タイムスタンプを記録（ウォッチドッグがフリーズ vs 正常待機を識別するため）"""
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, WATCHDOG_HEARTBEAT_FILENAME)
    payload = {
        "pid": int(pid or os.getpid()),
        "activity_ts": float(activity_ts or time.time()),
        "written_ts": time.time(),
        "mode": str(mode or "running"),
        "stage": str(stage or "")[:80],
    }
    with _RUNTIME_STATE_LOCK:
        return _atomic_write_json(path, payload)


def read_watchdog_heartbeat(base_dir: str) -> dict:
    """最新のウォッチドッグハートビートを読込"""
    db_dir = get_db_dir(base_dir)
    path = os.path.join(db_dir, WATCHDOG_HEARTBEAT_FILENAME)
    with _RUNTIME_STATE_LOCK:
        return _safe_read_json(path)
