# X (Twitter) 自動DM・リプライ・送信ツール Pro

Playwright (Python 3.12) を使用した、人間らしい操作＆凍結（BAN）対策済みの自動DM送信ツールです。

---

## 📁 フォルダ構成（整理済み・役割別フォルダ構成）

ツール本体・ログ・DB・スクショ・補助バッチを専用フォルダごとに整理しています。
普段の起動はルートにある **`01_このPCでツール起動.bat`** だけです。

```
x_auto_dm_tool/
├── 01_このPCでツール起動.bat               # ★普段はこれをダブルクリックで起動
├── アカウント情報.xlsx                       # アカウント設定・認証情報
├── アカウント名.xlsx                         # 共通ターゲット・キーワード・AIプロンプト設定
├── wqwq1320.xlsx / sub_account_02.xlsx       # アカウント個別設定サンプル
├── README.md                                 # 使い方マニュアル
│
├── python/                                   # 【Pythonプログラム・ビルド設定専用フォルダ】
│   ├── gui_launcher.py                       # GUIアプリ画面本体 (Tkinter)
│   ├── main.py                               # メイン処理エントリポイント
│   ├── ai_generator.py                       # AI文章生成エンジン統合モジュール
│   ├── browser_controller.py                 # Playwright操作
│   ├── config_manager.py                     # Excel読み込み・管理
│   ├── db_manager.py                         # SQLite3 重複送信防止・状態管理
│   ├── edit_account.py                       # アカウント編集用ブラウザ起動
│   ├── test_single.py                        # 単体テストスクリプト
│   ├── chrome_launcher.py                    # 正規Chrome手動プロファイル起動
│   ├── diagnose.py                           # 環境診断スクリプト
│   ├── build_dist_package.py                 # 他PC配布用パッケージ自動ビルド
│   ├── x_auto_dm.spec                        # PyInstaller ビルド設定
│   └── requirements.txt                      # 依存ライブラリ一覧
│
├── tools/                                    # 【初回構築・ZIP作成・修復・診断バッチ専用フォルダ】
│   ├── 00_初回環境構築_必要な場合.bat          # 初回環境構築 (pip & Playwright Chromium)
│   ├── 02_他PC用ZIP作成_コンパイル.bat        # 他PC用EXE化＆ブラウザ同梱ZIPを自動生成
│   ├── chrome_launcher.bat                   # 正規Chrome手動ログインプロファイル作成
│   ├── 【エラー診断】起動テスト_画面が消える時はこれ.bat
│   └── 【修復】ブラウザ起動エラー解消.bat
│
├── logフォルダ/                              # 【ログ専用フォルダ】実行ログ・起動エラーログ
├── dbフォルダ/                               # 【DB専用フォルダ】アカウント別.DB & 稼働状態JSON
├── スクショフォルダ/                         # 【スクショ専用フォルダ】エラー発生時PNG自動保存先
└── browser_profiles/                         # 【プロファイル専用フォルダ】ログイン済みCookie/セッション保存先
```

---

## 📦 Pythonが入っていない他PCへ配布して「解凍するだけ」で動かす手順

Pythonが入っているこのPCで**一度だけ**コンパイルを行い、生成されたフォルダまたはZIPを他PCへコピーします。

### ステップ1: PythonがあるPCでビルドを実行
`tools\02_他PC用ZIP作成_コンパイル.bat` をダブルクリック（またはGUIの「📦 他PC配布用パッケージ作成」ボタンをクリック）します。
自動的に以下が実行されます：
1. PyInstallerで全機能統合EXE（`x_auto_dm_gui.exe`）を1つだけビルド
2. Playwright Chromiumブラウザ本体を `_internal/ms-playwright` に同梱（Firefox/WebKitは除外して軽量化）
3. `dist\【他PC用】x_auto_dm_tool\` フォルダと `【他PC用】x_auto_dm_tool_完全版.zip` を自動生成！

### ステップ2: Pythonが入っていないPCへコピー
作成された `【他PC用】x_auto_dm_tool_完全版.zip`（または `dist\【他PC用】x_auto_dm_tool` フォルダ）をUSBメモリやGoogle Drive等で別PCへコピーします。

### ステップ3: 他のPCで実行（Pythonインストール不要！）
1. ZIPファイルを右クリック ➜ **「すべて展開」** で解凍します。
2. フォルダ内の `ツール起動_CMDなし.vbs` または `ツール起動.bat`（あるいは `x_auto_dm_gui.exe`）をダブルクリックするだけで即座に起動します！
   ※ 他のPC側でのPythonインストール、pipコマンド、ブラウザダウンロードは【一切不要】です！
   ※ 「WindowsによってPCが保護されました」と出た場合は「詳細情報」➜「実行」をクリックしてください。

---

## ⚠️ トラブルシューティング

### Q1. 「一瞬黒くなって消える」「'python' は認識されていません」
- Pythonが入っているPCでセットアップする場合は、Microsoft Storeで「Python 3.12」を入手し、`tools\00_初回環境構築_必要な場合.bat` を実行してください。
- 原因を調べたい場合は `tools\【エラー診断】起動テスト_画面が消える時はこれ.bat` を実行するか、`logフォルダ\launch_error.log` を確認してください。
- Pythonを入れずに他PCで使いたい場合は、必ず **ビルド済みの `【他PC用】x_auto_dm_tool_完全版.zip`** を展開して起動してください。
