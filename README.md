# Excel VBA & UserForm Extractor (Standalone)

Excelがインストールされていない環境でも動作する、完全スタンドアロン型のVBA/ユーザーフォーム抽出・構造解析ツールです。
Windows 11の**スマート アプリ コントロール（SAC）対策**および**インストーラー文字化け対策（Nuitka + NSIS パッチ）**を取り入れたビルド環境を標準搭載しています。

---

## 主な機能

- **高速・スレッドセーフ抽出**: GUIフリーズを防ぐスレッドセーフ設計とインメモリ走査
- **抽出進行状況の詳細表示**: ファイル単位・モジュール単位・ZIP圧縮時のリアルタイム進捗ラベルとプログレスバー
- **パスワード保護（暗号化）ブックの復号・抽出対応**: 読み取りパスワード付きブック（`.xlsm` / `.xlsb` / `.xls`）をメモリ上で安全に復号してVBA・フォームのみを抽出（平文Excelファイルはディスクに出力しません。事前共通パスワード入力および実行時の個別パスワード入力ダイアログに対応）
- **日本語文字コード自動判定 & 文字化け自動復元**: CP932 (Shift_JIS / Windows-31J) 優先判定と、西欧コードページ誤認によるモジバケ自動修復
- **ユーザーフォーム解析強化**: コントロール配置（CLSID）およびフォーム内の日本語キャプション文字列抽出

---

## 1. ファイル・ディレクトリ配置ツリー

リポジトリ直下の構成、およびビルド実行後の配置は以下のようになります。

```text
vba-extractor-project/
│
├── vba_extractor_gui.py        # [必須] 抽出ツールのメインGUIスクリプト
├── build.py                    # [必須] Nuitka + NSIS 自動ビルドスクリプト（パッチ機能内蔵）
├── requirements.txt            # [推奨] 依存ライブラリ定義
├── README.md                   # 本ドキュメント
│
├── dist/                       # [自動生成] ビルド成果物の出力先
│   ├── VBA_Extractor_v1.0.0_setup.exe     # ★推奨: NSISインストーラー版 (SAC回避・日本語UI)
│   ├── VBA_Extractor_v1.0.0_portable.exe  # ポータブル単一EXE版 (AppData固定キャッシュ展開)
│   └── VBA_Extractor.dist/                # Standalone中間ディレクトリ
│
└── extracted_projects/         # [自動生成] ツール実行時のVBA抽出先 (またはZIP成果物内)
    └── (ブック名)/
        ├── 抽出サマリー.md            # 表形式・markdownlint完全準拠のサマリーレポート
        ├── プロジェクト構成情報.json  # プロジェクトメタデータ (JSON)
        ├── 標準モジュール/            # 標準モジュール (.bas)
        ├── ユーザーフォーム/          # ユーザーフォーム (.frm.bas)
        ├── クラスモジュール/          # クラスモジュール (.cls)
        └── シート・ブック/            # ドキュメントモジュール (.cls, ThisWorkbook, Sheet1 等)
```

---

## 2. インストール・環境構築

```bash
pip install customtkinter tkinterdnd2 oletools olefile msoffcrypto-tool nuitka zstandard
```

---

## 3. アプリケーションの直接起動

Python環境からそのまま起動して動作確認ができます。

```bash
python vba_extractor_gui.py
```

---

## 4. 配布用 EXE のビルド手順（知見を反映した設計）

`build.py` を実行するだけで、2種類の配布パッケージを用途に合わせて自動生成します。

### 両方（インストーラー版 + ポータブル版）を一括ビルド

```bash
python build.py --all
```

### 個別ビルド

```bash
# 推奨: インストーラー版のみ (_setup.exe)
python build.py --installer

# ポータブル版のみ (_portable.exe)
python build.py --portable

# 前回の成果物を消してクリーンビルド
python build.py --clean --all
```

---

## 5. 本ビルドシステムに組み込まれている重要対策

### ① Windows 11 スマート アプリ コントロール（SAC）対策

- **インストーラー版 (`_setup.exe`)**:
  - 管理者権限不要のユーザー領域（`%LOCALAPPDATA%\Programs\VBA-Migration-Tools\VBA_Extractor`）に正規インストール。
  - スタートメニューおよびデスクトップに `VBA抽出ツール.lnk` を作成。
- **ポータブル版 (`_portable.exe`)**:
  - 通常の Onefile で問題となる `%TEMP%` への未署名 DLL 動的展開を廃止。
  - `--onefile-tempdir-spec` により `%LOCALAPPDATA%\VBA-Migration-Tools\VBA_Extractor\v1.0.0` の固定キャッシュ領域に展開。2回目以降の起動が高速化され、SACでブロックされにくい構造になっています。

### ② Nuitka + NSIS の日本語文字化け・英語UI自動パッチ

- ビルド時に `build.py` がローカルの Nuitka パッケージを自動走査し、`installer.nsi` を **UTF-8 BOM付き (`utf-8-sig`)** で出力するようにパッチを適用します。これにより英語ロケール（GitHub Actions等）でビルドしてもアプリ名が文字化けしません。
- NSIS の言語定義に `MUI_LANGUAGE "Japanese"` を先頭挿入し、インストーラー画面の表記を自動で日本語化します。

### ③ アセット同梱の完全化

- `customtkinter` のテーマ定義JSONやフォント、`tkinterdnd2` のネイティブバインディング（`tkdnd` DLL群）を `--include-package` および `--include-package-data` で漏れなくバイナリ内にバンドルします。
