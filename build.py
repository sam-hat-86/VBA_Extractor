import sys
import os
import shutil
import subprocess
import argparse
from pathlib import Path

# ==========================================
# アプリケーションメタデータ定数
# ==========================================
APP_NAME = "VBA_Extractor"
APP_VERSION = "1.0.0"
COMPANY_NAME = "VBA-Migration-Tools"
SHORTCUT_NAME = "VBA抽出ツール"
FILE_DESCRIPTION = "Excel VBA & UserForm Extractor (Standalone)"

# 出力ファイル名
SETUP_EXE_NAME = f"{APP_NAME}_v{APP_VERSION}_setup.exe"
PORTABLE_EXE_NAME = f"{APP_NAME}_v{APP_VERSION}_portable.exe"

# NSIS インストール先定義（管理者権限不要のユーザー領域）
INSTALL_DIR_SPEC = rf"$LOCALAPPDATA\Programs\{COMPANY_NAME}\{APP_NAME}"

# ポータブル版の展開先（%TEMP% へのランダム展開を避け、SACブロックを低減）
PORTABLE_CACHE_SPEC = r"{CACHE_DIR}/" + COMPANY_NAME + r"/" + APP_NAME + r"/v" + APP_VERSION

SCRIPT_DIR = Path(__file__).resolve().parent
ENTRY_POINT = SCRIPT_DIR / "vba_extractor_gui.py"
OUTPUT_DIR = SCRIPT_DIR / "dist"

# ==========================================
# Nuitka NSIS バックエンドのパッチ関数
# ==========================================
def patch_nuitka_nsis() -> bool:
    """
    Nuitka の NSIS 出力における地雷を回避するパッチ:
    1. installer.nsi を UTF-8 BOM 付き (utf-8-sig) で書き出させ、CP1252 環境での文字化けを防ぐ
    2. NSIS テンプレートの言語設定に 'Japanese' を先頭追加して UI を日本語化する
    """
    try:
        import nuitka
        nuitka_dir = Path(nuitka.__file__).resolve().parent
        backends_dir = nuitka_dir / "installer" / "backends"

        backend_py = backends_dir / "NsisBackend.py"
        template_nsi = backends_dir / "NsisTemplate.nsi"

        if not backend_py.exists() or not template_nsi.exists():
            print("[WARN] Nuitka NSIS 関連ファイルが見つかりません。パッチをスキップします。")
            return False

        # 1. NsisBackend.py の encoding="utf8" -> encoding="utf-8-sig" 置換
        backend_content = backend_py.read_text(encoding="utf-8")
        target_utf8 = 'contents=script_source, encoding="utf8"'
        patched_utf8 = 'contents=script_source, encoding="utf-8-sig"'

        if target_utf8 in backend_content:
            backend_content = backend_content.replace(target_utf8, patched_utf8)
            backend_py.write_text(backend_content, encoding="utf-8")
            print("[OK] Nuitka NSIS backend をパッチしました (UTF-8 BOM付与)")
        elif patched_utf8 in backend_content:
            print("[INFO] Nuitka NSIS backend は既にパッチ適用済みです (UTF-8 BOM)")
        else:
            print("[WARN] NsisBackend.py 内に対象のエンコード指定文字列が見つかりませんでした。")

        # 2. NsisTemplate.nsi の言語設定に Japanese を追加
        template_content = template_nsi.read_text(encoding="utf-8")
        target_lang = '!insertmacro MUI_LANGUAGE "English"'
        patched_lang = '!insertmacro MUI_LANGUAGE "Japanese"\n!insertmacro MUI_LANGUAGE "English"'

        if target_lang in template_content and 'MUI_LANGUAGE "Japanese"' not in template_content:
            template_content = template_content.replace(target_lang, patched_lang, 1)
            template_nsi.write_text(template_content, encoding="utf-8")
            print("[OK] Nuitka NSIS template をパッチしました (日本語UI言語追加)")
        elif 'MUI_LANGUAGE "Japanese"' in template_content:
            print("[INFO] Nuitka NSIS template は既に日本語化パッチ適用済みです")

        return True
    except Exception as e:
        print(f"[WARN] Nuitka NSIS パッチ処理中にエラーが発生しました: {e}")
        return False

# ==========================================
# 共通オプション構築 (最適化・高速化フラグ含む)
# ==========================================
def get_base_options() -> list:
    opts = [
        sys.executable, "-m", "nuitka",
        "--update-check=never",
        "--windows-console-mode=disable",
        "--assume-yes-for-downloads",
        "--enable-plugin=tk-inter",
        # CustomTkinter & TkinterDnD2 の同梱
        "--include-package=customtkinter",
        "--include-package-data=customtkinter",
        "--include-package=tkinterdnd2",
        "--include-package-data=tkinterdnd2",
        # OLE & 暗号化ライブラリの同梱
        "--include-package=oletools",
        "--include-package=olefile",
        "--include-package=msoffcrypto",
        "--include-package=cryptography",
        # 不要モジュール除外（バイナリ軽量化・起動高速化）
        "--nofollow-import-to=unittest,test,pydoc,idlelib,tkinter.test",
        # LTO 最適化 (Link-Time Optimization)
        "--lto=yes",
        # メタデータ設定
        f"--windows-company-name={COMPANY_NAME}",
        f"--windows-product-name={SHORTCUT_NAME}",
        f"--windows-file-description={FILE_DESCRIPTION}",
        f"--windows-file-version={APP_VERSION}",
        f"--windows-product-version={APP_VERSION}",
        f"--output-dir={OUTPUT_DIR}",
    ]
    return opts

# ==========================================
# インストーラー版ビルド (NSIS)
# ==========================================
def build_installer():
    print("\n==========================================")
    print(f"ビルド開始: インストーラー版 ({SETUP_EXE_NAME})")
    print("==========================================")
    patch_nuitka_nsis()

    cmd = get_base_options() + [
        "--standalone",
        f"--output-filename={APP_NAME}.exe",
        "--windows-create-installer",
        f"--windows-installer-output={SETUP_EXE_NAME}",
        "--windows-installer-shortcuts=desktop,start-menu",
        "--windows-installer-mode=user",
        f"--windows-installer-install-dir={INSTALL_DIR_SPEC}",
        str(ENTRY_POINT),
    ]

    print("実行コマンド:", " ".join(cmd))
    res = subprocess.run(cmd)
    if res.returncode == 0:
        print(f"\n[成功] インストーラーが正常に生成されました: {OUTPUT_DIR / SETUP_EXE_NAME}")
    else:
        print(f"\n[失敗] インストーラーのビルドに失敗しました (Exit Code: {res.returncode})")
        sys.exit(res.returncode)

# ==========================================
# ポータブル版ビルド (Onefile + AppData固定キャッシュ)
# ==========================================
def build_portable():
    print("\n==========================================")
    print(f"ビルド開始: ポータブル版 ({PORTABLE_EXE_NAME})")
    print("==========================================")

    cmd = get_base_options() + [
        "--onefile",
        f"--output-filename={PORTABLE_EXE_NAME}",
        f"--onefile-tempdir-spec={PORTABLE_CACHE_SPEC}",
        str(ENTRY_POINT),
    ]

    print("実行コマンド:", " ".join(cmd))
    res = subprocess.run(cmd)
    if res.returncode == 0:
        print(f"\n[成功] ポータブル版が正常に生成されました: {OUTPUT_DIR / PORTABLE_EXE_NAME}")
    else:
        print(f"\n[失敗] ポータブル版のビルドに失敗しました (Exit Code: {res.returncode})")
        sys.exit(res.returncode)

# ==========================================
# CLI エントリーポイント
# ==========================================
def main():
    parser = argparse.ArgumentParser(description="VBA Extractor 最適化ビルドスクリプト (Nuitka + NSIS)")
    parser.add_argument("--installer", action="store_true", help="インストーラー版 (_setup.exe) のみビルド")
    parser.add_argument("--portable", action="store_true", help="ポータブル版 (_portable.exe) のみビルド")
    parser.add_argument("--all", action="store_true", help="両方のパッケージをビルド (デフォルト)")
    parser.add_argument("--clean", action="store_true", help="過去のビルド成果物 (dist/) をクリーンアップ")

    args = parser.parse_args()

    if not ENTRY_POINT.exists():
        print(f"[エラー] エントリーポイントが見つかりません: {ENTRY_POINT}")
        sys.exit(1)

    if args.clean and OUTPUT_DIR.exists():
        print(f"成果物ディレクトリをクリーンアップ中: {OUTPUT_DIR}")
        shutil.rmtree(OUTPUT_DIR, ignore_errors=True)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # デフォルト (オプション未指定) または --all 指定時はインストーラーとポータブルの両方をビルド
    if args.all or (not args.installer and not args.portable):
        build_installer()
        build_portable()
    elif args.installer:
        build_installer()
    elif args.portable:
        build_portable()

if __name__ == "__main__":
    main()
