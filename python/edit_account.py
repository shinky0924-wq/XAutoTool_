# -*- coding: utf-8 -*-
"""
X(Twitter) アカウント編集・設定確認モード (ウィンドウ保持)
ブラウザを起動してログインし、ユーザーがアカウント情報を編集・確認できるようにウィンドウを開いたまま待機します。
"""

import os
import sys
import time

if sys.platform == "win32":
    try:
        if sys.stdout is not None:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if sys.stderr is not None:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

import re
from config_manager import ConfigManager
from db_manager import sanitize_filename, normalize_screen_name
from browser_controller import XBrowserController

def sanitize_filename(name: str) -> str:
    try:
        clean = re.sub(r'[\/*?:"<>|]', '_', str(name or "").strip())
        return clean or "unknown_account"
    except Exception:
        return "unknown_account"

def main():
    print("=" * 60)
    print("  🌐 X(Twitter) アカウント編集・設定確認モード (ウィンドウ保持)")
    print("=" * 60)

    if getattr(sys, 'frozen', False):
        base_dir = os.path.dirname(sys.executable)
    else:
        env_dir = os.environ.get("X_AUTO_DM_BASE_DIR", "").strip().strip('"')
        d = os.path.dirname(os.path.abspath(__file__))
        base_dir = os.path.normpath(env_dir) if (env_dir and os.path.isdir(env_dir)) else (os.path.dirname(d) if os.path.basename(d) in ("_app", "python") else d)
    acc_path = os.path.join(base_dir, "アカウント情報.xlsx")
    target_path = os.path.join(base_dir, "アカウント名.xlsx")
    config_mgr = ConfigManager(acc_path, target_path)

    accounts = config_mgr.load_accounts()
    if not accounts:
        print("❌ アカウント情報.xlsx からアカウントが読み込めませんでした。")
        return

    first_acc = accounts[0]
    account_id = ""
    for k, v in first_acc.items():
        if k and v is not None and str(v).strip():
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(m in k_clean for m in ["アカウントid", "アカウント名", "ユーザー名", "id"]):
                account_id = str(v).strip()
                break
    account_id = account_id or first_acc.get("アカウントID", "").strip()

    auth_token = ""
    for k, v in first_acc.items():
        if k and v is not None and str(v).strip():
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(m in k_clean for m in ["auth_token", "authtoken", "セッションid", "session_id", "token", "クッキー", "cookie"]):
                auth_token = str(v).strip()
                break

    password = ""
    for k, v in first_acc.items():
        if k and v is not None and str(v).strip():
            k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
            if any(m in k_clean for m in ["アカウントpw", "アカウントパスワード", "パスワード", "password", "pass", "pw", "暗証番号"]):
                s = str(v).strip()
                if s.endswith(".0") and s[:-2].isdigit():
                    password = s[:-2]
                else:
                    password = s
                break

    acc_target_path = config_mgr.get_target_path_for_account(account_id)
    acc_settings = config_mgr.load_account_settings(account_id, target_path_override=acc_target_path, fallback_acc=first_acc)
    dm_passcode = str(acc_settings.get("dm_passcode", "") or "").strip()
    if not dm_passcode:
        dm_raw = ""
        for k, v in first_acc.items():
            if k and v is not None and str(v).strip():
                k_clean = str(k).replace(" ", "").replace("　", "").replace("_", "").lower()
                if any(m in k_clean for m in ["dmパスコード", "パスコード", "暗号化パスコード", "暗号化キー", "pin", "2fa", "passcode"]):
                    dm_raw = str(v).strip()
                    break
        dm_passcode = dm_raw[:-2] if dm_raw.endswith(".0") and dm_raw[:-2].isdigit() else dm_raw
    if not dm_passcode:
        try:
            from db_manager import get_saved_passcodes
            saved_passes = get_saved_passcodes(base_dir)
            dm_passcode = saved_passes.get(account_id, "") or saved_passes.get(normalize_screen_name(account_id), "")
        except Exception:
            pass

    print(f"🚀 アカウント: @{account_id} でブラウザを起動します (画面表示)...")
    profile_dir = os.path.join(base_dir, "browser_profiles", sanitize_filename(account_id))
    browser_ctrl = XBrowserController(headless=False, user_data_dir=profile_dir, base_dir=base_dir)
    try:
        browser_ctrl.start()
        success = browser_ctrl.login(account_id=account_id, auth_token=auth_token, password=password, passcode=dm_passcode)
        if success:
            print(f"✅ @{account_id} のログインに成功しました！")
            try:
                browser_ctrl.save_portable_session(clear_rebind_flag=True)
            except Exception:
                pass
            page = browser_ctrl.ensure_page()
            try:
                page.goto(f"https://x.com/{account_id}", timeout=30000, wait_until="domcontentloaded")
            except Exception:
                pass
            print("")
            print("=" * 60)
            print("✨ 【アカウント編集待機中】ブラウザウィンドウを開いたまま保持しています。")
            print("   ・プロフィールの変更（アイコン、ヘッダー、名前、自己紹介文）")
            print("   ・アカウント設定の確認（パスワード、2段階認証、通知設定など）")
            print("   上記の編集・確認を自由に行ってください。")
            print("   ※ 終了したい場合は、ブラウザ画面の「✕」ボタンで閉じるか、GUIで「強制停止」を押してください。")
            print("=" * 60)
            
            last_portable_save = time.time()
            while True:
                try:
                    if not browser_ctrl.page or browser_ctrl.page.is_closed():
                        print("ブラウザウィンドウが閉じられました。")
                        break
                    if time.time() - last_portable_save >= 5.0:
                        try:
                            browser_ctrl.save_portable_session(clear_rebind_flag=True)
                        except Exception:
                            pass
                        last_portable_save = time.time()
                    time.sleep(1)
                except Exception:
                    break
        else:
            browser_ctrl.capture_error_screenshot("edit_login_failed", account_id)
            print("❌ ログインに失敗しました。認証情報をご確認ください。")
            time.sleep(5)
    except Exception as e:
        print(f"エラー: {e}")
        try:
            browser_ctrl.capture_error_screenshot("edit_exception", account_id)
        except Exception:
            pass
    finally:
        browser_ctrl.close()
        print("アカウント編集セッションを終了しました。")

if __name__ == "__main__":
    main()
