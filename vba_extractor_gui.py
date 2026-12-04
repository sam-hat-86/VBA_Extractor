#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Excel VBA & UserForm Extractor (統合・最適化版)
- Excel本体不要・OLE2 / OOXML 完全解析
- 単一スクリプト完結 / 高速化・スレッド安全性担保
- パスワード保護（暗号化）ブックのメモリ上復号・VBA抽出対応
- 日本語Shift_JIS (CP932) 自動判定＆文字化け自動復元
- 詳細進行状況表示
"""

import sys
import os
import io
import zipfile
import re
import json
import threading
import shutil
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple, Set, Literal, Union

import olefile
from oletools.olevba import VBA_Parser
import msoffcrypto
from msoffcrypto.exceptions import InvalidKeyError
from msoffcrypto.format.ooxml import OOXMLFile

import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
from tkinterdnd2 import TkinterDnD, DND_FILES

# ==========================================
# 高速化のための事前コンパイル正規表現
# ==========================================
RE_CONTROL_CLSID = re.compile(
    rb"\{([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})\}"
)
RE_ASCII_STRINGS = re.compile(rb"[\x20-\x7E]{3,}")
RE_UTF16_STRINGS = re.compile(rb"(?:[\x20-\x7E\x80-\xFF]\x00){3,}")
# 日本語 Shift_JIS (CP932) のバイト列パターン
RE_SJIS_STRINGS = re.compile(
    rb"(?:[\x20-\x7e]|[\x81-\x9f\xe0-\xfc][\x40-\x7e\x80-\xfc]){3,}"
)
RE_JAPANESE_CHAR = re.compile(r"[\u3040-\u309f\u30a0-\u30ff\u4e00-\u9fff]")
RE_FILENAME_SANITIZE = re.compile(r'[\\/*?:"<>|\r\n\t]+')

# ユーザーフォーム上の主要コントロールのCLSIDマッピング
CONTROL_CLSID_MAP: Dict[str, str] = {
    "33ad4f50-6699-11cf-b70c-00aa0060d393": "CommandButton",
    "8bd22d10-85a2-11cf-9a98-00aa006009fa": "CommandButton",
    "8bd22d20-85a2-11cf-9a98-00aa006009fa": "TextBox",
    "8bd22d30-85a2-11cf-9a98-00aa006009fa": "Label",
    "8bd22d40-85a2-11cf-9a98-00aa006009fa": "CheckBox",
    "8bd22d50-85a2-11cf-9a98-00aa006009fa": "OptionButton",
    "8bd22d60-85a2-11cf-9a98-00aa006009fa": "ComboBox",
    "8bd22d70-85a2-11cf-9a98-00aa006009fa": "ListBox",
    "8bd22d80-85a2-11cf-9a98-00aa006009fa": "ScrollBar",
    "8bd22d90-85a2-11cf-9a98-00aa006009fa": "SpinButton",
    "8bd22da0-85a2-11cf-9a98-00aa006009fa": "Image",
    "8bd22db0-85a2-11cf-9a98-00aa006009fa": "TabStrip",
    "8bd22dc0-85a2-11cf-9a98-00aa006009fa": "MultiPage",
    "8bd22dd0-85a2-11cf-9a98-00aa006009fa": "Frame"
}

# ==========================================
# UIフォント設定 (BIZ UDPゴシック等の視認性重視UDフォント)
# ==========================================
def resolve_best_font_families() -> Tuple[str, str]:
    """システムで利用可能な最適な日本語フォントファミリ（BIZ UDPゴシック優先）を解決"""
    ui_candidates = [
        "BIZ UDPゴシック", "BIZ UDPGothic", "Yu Gothic UI", "Meiryo UI", "Segoe UI"
    ]
    mono_candidates = [
        "BIZ UDゴシック", "BIZ UDGothic", "Consolas", "MS Gothic"
    ]

    detected_ui = "Segoe UI"
    detected_mono = "Consolas"

    try:
        import tkinter.font as tkfont
        temp = tk.Tk()
        temp.withdraw()
        avail = set(tkfont.families(temp))
        temp.destroy()

        for f in ui_candidates:
            if f in avail:
                detected_ui = f
                break
        for f in mono_candidates:
            if f in avail:
                detected_mono = f
                break
    except Exception:
        pass

    return detected_ui, detected_mono

FONT_UI_FAMILY, FONT_MONO_FAMILY = resolve_best_font_families()

FontWeight = Literal["normal", "bold"]

def ui_font(size: int = 12, weight: FontWeight = "normal") -> ctk.CTkFont:
    """誰にとっても視認性の高いUDフォント (BIZ UDPゴシック等)"""
    return ctk.CTkFont(family=FONT_UI_FAMILY, size=size, weight=weight)

def mono_font(size: int = 11, weight: FontWeight = "normal") -> ctk.CTkFont:
    """等幅ログ用フォント (BIZ UDゴシック等)"""
    return ctk.CTkFont(family=FONT_MONO_FAMILY, size=size, weight=weight)

# ==========================================
# ユーティリティ関数群 (高速化・堅牢性)
# ==========================================
def safe_filename(name: str, fallback: str = "component") -> str:
    """Windows等のファイルシステムで安全に使用可能なファイル名に高速サニタイズ"""
    cleaned = RE_FILENAME_SANITIZE.sub("_", name).strip(". _")
    return cleaned if cleaned else fallback

# Excel内部の標準保護用デフォルト暗号化キー
VELVET_SWEATSHOP_PASSWORD = "VelvetSweatshop"

def is_file_encrypted(file_path: Path) -> bool:
    """Excelファイルがパスワード保護・暗号化されているかを高速事前検知"""
    try:
        with open(file_path, "rb") as f:
            office_file = msoffcrypto.OfficeFile(f)
            return office_file.is_encrypted()
    except Exception:
        return False

def decrypt_office_file(file_path: Path, password: str) -> bytes:
    """
    暗号化されたExcelファイルをメモリ上で復号してバイト列を返す（ディスクへの平文ブック出力なし）。
    パスワード不一致時は InvalidKeyError を送出。
    """
    with open(file_path, "rb") as f:
        office_file = msoffcrypto.OfficeFile(f)
        if isinstance(office_file, OOXMLFile):
            office_file.load_key(password=password, verify_password=True)
        else:
            # Xls97File 等の旧形式は load_key 内部で自動的にパスワード検証が行われる
            office_file.load_key(password=password)
        out_buf = io.BytesIO()
        office_file.decrypt(out_buf)
        return out_buf.getvalue()

def smart_decode_vba(vba_code: Any, raw_bytes: Optional[bytes] = None) -> str:
    """
    VBAソースコードの文字コード自動判別 & 文字化け自動復元
    - 生バイト列が提供されている場合は CP932 / UTF-8 を優先高精度判定
    - olevba が CP1252 等で誤判定した場合の文字化け (Mojibake) を自動検出・復元
    """
    if raw_bytes is not None and isinstance(raw_bytes, (bytes, bytearray)):
        data = bytes(raw_bytes)
        # 1. 高速ASCII判定
        try:
            return data.decode("ascii")
        except UnicodeDecodeError:
            pass

        # 2. UTF-8 (strict) 判定
        try:
            decoded_utf8 = data.decode("utf-8")
            if RE_JAPANESE_CHAR.search(decoded_utf8):
                return decoded_utf8
        except UnicodeDecodeError:
            pass

        # 3. 日本のVBA環境の標準: CP932 (Windows-31J / Shift_JIS)
        try:
            return data.decode("cp932")
        except UnicodeDecodeError:
            pass

        # 4. その他のフォールバック (EUC-JP, CP1252, UTF-16LE)
        for enc in ["euc_jp", "cp1252", "utf-16le"]:
            try:
                return data.decode(enc)
            except UnicodeDecodeError:
                continue
        return data.decode("cp932", errors="replace")

    # 文字列として渡された場合
    if isinstance(vba_code, str):
        # olevba が CP1252 等でデコードした結果、日本語がラテン文字に化けているかを検証
        if any(ord(c) >= 0x80 for c in vba_code):
            for orig_codec in ["cp1252", "latin1"]:
                try:
                    re_encoded = vba_code.encode(orig_codec)
                    recovered = re_encoded.decode("cp932")
                    if RE_JAPANESE_CHAR.search(recovered):
                        return recovered
                except Exception:
                    pass
        return vba_code

    if isinstance(vba_code, (bytes, bytearray)):
        return smart_decode_vba(None, raw_bytes=bytes(vba_code))

    return "" if vba_code is None else str(vba_code)

def extract_vba_bin_from_zip(source: Union[Path, bytes, io.BytesIO]) -> Optional[bytes]:
    """ZIPコンテナ(.xlsm / .xlsb または復号済みバイト列)から vbaProject.bin を高速抽出（大文字小文字対応）"""
    try:
        zip_input: Union[Path, io.BytesIO] = (
            io.BytesIO(source) if isinstance(source, (bytes, bytearray)) else source
        )
        with zipfile.ZipFile(zip_input, "r") as z:
            name_map = {name.lower(): name for name in z.namelist()}
            for target in ["xl/vbaproject.bin", "vbaproject.bin"]:
                if target in name_map:
                    return z.read(name_map[target])
    except Exception:
        return None
    return None

# ==========================================
# コンポーネントカテゴリ設定 (日本語ディレクトリ・ラベル対応)
# ==========================================
CATEGORY_CONFIG: Dict[str, Dict[str, str]] = {
    "modules": {
        "dir_name": "標準モジュール",
        "label": "標準モジュール",
        "ext": ".bas"
    },
    "forms": {
        "dir_name": "ユーザーフォーム",
        "label": "ユーザーフォーム",
        "ext": ".frm.bas"
    },
    "classes": {
        "dir_name": "クラスモジュール",
        "label": "クラスモジュール",
        "ext": ".cls"
    },
    "documents": {
        "dir_name": "シート・ブック",
        "label": "シート・ブック",
        "ext": ".cls"
    }
}

def parse_project_stream(ole: olefile.OleFileIO) -> Dict[str, str]:
    """
    VBAプロジェクトの PROJECT ストリーム (MS-OVBA 仕様 2.3.4) を解析し、
    各モジュール名からカテゴリ ("modules", "classes", "forms", "documents") への
    正確なマッピングを生成（100% 確実な種別判定）
    """
    mapping: Dict[str, str] = {}
    project_stream_candidates = [
        ["PROJECT"],
        ["project"],
        ["VBA", "PROJECT"],
        ["VBA", "project"],
        ["_VBA_PROJECT_CUR", "VBA", "PROJECT"]
    ]

    target_stream = None
    for cand in project_stream_candidates:
        if ole.exists(cand):
            target_stream = cand
            break

    if not target_stream:
        try:
            for s in ole.listdir():
                if s and s[-1].upper() == "PROJECT":
                    target_stream = s
                    break
        except Exception:
            pass

    if not target_stream:
        return mapping

    try:
        with ole.openstream(target_stream) as s:
            raw_bytes = s.read()
            text = smart_decode_vba(None, raw_bytes=raw_bytes)

            # Module=Module1
            for m in re.finditer(r"^Module=([^\r\n]+)", text, re.M):
                name = m.group(1).strip()
                mapping[name.lower()] = "modules"
            # Class=Class1
            for m in re.finditer(r"^Class=([^\r\n]+)", text, re.M):
                name = m.group(1).strip()
                mapping[name.lower()] = "classes"
            # BaseClass=UserForm1 (ユーザーフォーム)
            for m in re.finditer(r"^BaseClass=([^\r\n]+)", text, re.M):
                name = m.group(1).strip()
                mapping[name.lower()] = "forms"
            # Document=ThisWorkbook/&H00000000
            for m in re.finditer(r"^Document=([^\r\n/]+)", text, re.M):
                name = m.group(1).strip()
                mapping[name.lower()] = "documents"
    except Exception:
        pass

    return mapping

def find_form_storages(ole: olefile.OleFileIO) -> Set[str]:
    """
    OLEストレージ構造を解析し、子ストリームに 'f' (FormControl) または 'o' (EmbeddedControls)
    を持つストレージ（ユーザーフォーム）の名前一覧を検出
    """
    form_names: Set[str] = set()
    try:
        for entry in ole.listdir():
            if len(entry) >= 2:
                last_part = entry[-1].lower()
                if last_part in ("f", "o"):
                    # 直前のストレージ名がフォーム名
                    parent_storage = entry[-2]
                    form_names.add(parent_storage)
    except Exception:
        pass
    return form_names

def parse_form_stream(ole: olefile.OleFileIO, form_name: str) -> Dict[str, Any]:
    """ユーザーフォームのバイナリストリームからUI要素とテキスト文字列（日本語含む）を高速解析"""
    form_data: Dict[str, Any] = {
        "form_name": form_name,
        "controls": [],
        "strings_detected": []
    }

    try:
        streams = ole.listdir()
    except Exception:
        return form_data

    form_name_lower = form_name.lower()
    form_streams = [
        s for s in streams
        if any(part.lower() == form_name_lower for part in s)
    ]

    detected_texts: Set[str] = set()
    for s_path in form_streams:
        try:
            with ole.openstream(s_path) as s:
                content = s.read()
                # 1. ASCII文字列
                for m in RE_ASCII_STRINGS.findall(content):
                    decoded = m.decode("ascii", errors="ignore")
                    if not decoded.startswith("Stdole") and not decoded.startswith("Forms."):
                        detected_texts.add(decoded)

                # 2. UTF-16LE文字列
                for m in RE_UTF16_STRINGS.findall(content):
                    try:
                        decoded_u16 = m.decode("utf-16le", errors="ignore").strip()
                        if decoded_u16:
                            detected_texts.add(decoded_u16)
                    except Exception:
                        pass

                # 3. 日本語 CP932 (Shift_JIS) 文字列
                for m in RE_SJIS_STRINGS.findall(content):
                    try:
                        decoded_sjis = m.decode("cp932", errors="ignore").strip()
                        if decoded_sjis and RE_JAPANESE_CHAR.search(decoded_sjis):
                            detected_texts.add(decoded_sjis)
                    except Exception:
                        pass
        except Exception:
            continue

    form_data["strings_detected"] = sorted(list(detected_texts))

    # コントロール定義ストリーム ('f') の解析
    f_candidates = [s for s in form_streams if s[-1].lower() == "f"]
    if not f_candidates and ole.exists([form_name, "f"]):
        f_candidates.append([form_name, "f"])

    for f_stream_path in f_candidates:
        try:
            with ole.openstream(f_stream_path) as s:
                f_data = s.read()
                for m in RE_CONTROL_CLSID.finditer(f_data):
                    clsid_str = m.group(1).decode("ascii").lower()
                    ctrl_type = CONTROL_CLSID_MAP.get(clsid_str, "CustomControl")
                    form_data["controls"].append({
                        "type": ctrl_type,
                        "clsid": clsid_str
                    })
        except Exception:
            pass

    return form_data

# ==========================================
# GUI コンポーネント
# ==========================================
class CTkDnD(ctk.CTk, TkinterDnD.DnDWrapper):
    """CustomTkinter と TkinterDnD2 の多重継承基底クラス"""
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.TkdndVersion = TkinterDnD._require(self)

class PasswordPromptDialog(ctk.CTkToplevel):
    """暗号化Excelファイルのパスワード入力用モーダルダイアログ"""
    def __init__(
        self,
        parent: ctk.CTk,
        file_name: str,
        error_message: str = "",
        allow_skip_all: bool = False
    ):
        super().__init__(parent)
        self.title("パスワード保護の解除")
        self.geometry("480x290")
        self.resizable(False, False)
        self.configure(fg_color="#242424")
        self.transient(parent)

        self.result: Dict[str, Any] = {
            "action": "skip",
            "password": "",
            "apply_to_all": True
        }

        # 親ウィンドウ中央に配置
        self.update_idletasks()
        try:
            px = parent.winfo_rootx() + (parent.winfo_width() - 480) // 2
            py = parent.winfo_rooty() + (parent.winfo_height() - 290) // 2
            self.geometry(f"480x290+{max(0, px)}+{max(0, py)}")
        except Exception:
            pass

        lbl_header = ctk.CTkLabel(
            self,
            text="🔒 パスワード保護されたファイルです",
            font=ui_font(size=15, weight="bold"),
            anchor="w"
        )
        lbl_header.pack(fill="x", padx=20, pady=(16, 4))

        lbl_file = ctk.CTkLabel(
            self,
            text=f"対象: {file_name}",
            font=ui_font(size=12, weight="bold"),
            text_color="#90CAF9",
            anchor="w"
        )
        lbl_file.pack(fill="x", padx=20, pady=(0, 6))

        if error_message:
            lbl_err = ctk.CTkLabel(
                self,
                text=f"⚠ {error_message}",
                font=ui_font(size=11, weight="bold"),
                text_color="#FF6B6B",
                anchor="w"
            )
            lbl_err.pack(fill="x", padx=20, pady=(0, 6))
        else:
            lbl_desc = ctk.CTkLabel(
                self,
                text="読み取りパスワードを入力してください（メモリ上で復号しVBAのみ抽出します）",
                font=ui_font(size=11),
                text_color="gray",
                anchor="w"
            )
            lbl_desc.pack(fill="x", padx=20, pady=(0, 6))

        self.entry_pw = ctk.CTkEntry(
            self,
            font=ui_font(size=13),
            height=34,
            show="●",
            placeholder_text="パスワードを入力..."
        )
        self.entry_pw.pack(fill="x", padx=20, pady=(2, 8))
        self.entry_pw.bind("<Return>", lambda _e: self._on_submit())
        self.bind("<Escape>", lambda _e: self._on_skip())

        frame_opts = ctk.CTkFrame(self, fg_color="transparent")
        frame_opts.pack(fill="x", padx=20, pady=(0, 12))

        self.var_show = tk.BooleanVar(value=False)
        chk_show = ctk.CTkCheckBox(
            frame_opts,
            text="パスワードを表示",
            variable=self.var_show,
            font=ui_font(size=11),
            checkbox_width=18,
            checkbox_height=18,
            command=self._toggle_show
        )
        chk_show.pack(side="left", padx=(0, 16))

        self.var_apply_all = tk.BooleanVar(value=True)
        chk_apply_all = ctk.CTkCheckBox(
            frame_opts,
            text="以降の暗号化ファイルにも試す",
            variable=self.var_apply_all,
            font=ui_font(size=11),
            checkbox_width=18,
            checkbox_height=18
        )
        chk_apply_all.pack(side="left")

        frame_btns = ctk.CTkFrame(self, fg_color="transparent")
        frame_btns.pack(fill="x", padx=20, pady=(4, 16))

        btn_submit = ctk.CTkButton(
            frame_btns,
            text="解除して抽出",
            font=ui_font(size=12, weight="bold"),
            height=32,
            command=self._on_submit
        )
        btn_submit.pack(side="left", fill="x", expand=True, padx=(0, 6))

        btn_skip = ctk.CTkButton(
            frame_btns,
            text="スキップ",
            font=ui_font(size=12),
            width=90,
            height=32,
            fg_color="#444444",
            hover_color="#555555",
            command=self._on_skip
        )
        btn_skip.pack(side="left", padx=(0, 6 if allow_skip_all else 0))

        if allow_skip_all:
            btn_skip_all = ctk.CTkButton(
                frame_btns,
                text="以降すべてスキップ",
                font=ui_font(size=11),
                width=125,
                height=32,
                fg_color="#3A3A3A",
                hover_color="#4A4A4A",
                command=self._on_skip_all
            )
            btn_skip_all.pack(side="left")

        self.protocol("WM_DELETE_WINDOW", self._on_skip)
        self.grab_set()
        self.after(50, self.entry_pw.focus_set)

    def _toggle_show(self):
        self.entry_pw.configure(show="" if self.var_show.get() else "●")

    def _on_submit(self):
        self.result = {
            "action": "submit",
            "password": self.entry_pw.get(),
            "apply_to_all": self.var_apply_all.get()
        }
        self.grab_release()
        self.destroy()

    def _on_skip(self):
        self.result = {
            "action": "skip",
            "password": "",
            "apply_to_all": False
        }
        self.grab_release()
        self.destroy()

    def _on_skip_all(self):
        self.result = {
            "action": "skip_all",
            "password": "",
            "apply_to_all": False
        }
        self.grab_release()
        self.destroy()


class FileListItem:
    """スクロールリスト内の各ファイル行コンポーネント"""
    def __init__(self, master, file_path: Path, on_delete_callback, on_toggle_callback):
        self.file_path = file_path
        self.is_encrypted = is_file_encrypted(file_path)
        self.on_delete_callback = on_delete_callback
        self.on_toggle_callback = on_toggle_callback

        self.frame = ctk.CTkFrame(master, fg_color="#333333", corner_radius=6)
        self.frame.pack(fill="x", padx=5, pady=3)

        self.var_checked = tk.BooleanVar(value=True)
        self.chk = ctk.CTkCheckBox(
            self.frame,
            text="",
            variable=self.var_checked,
            width=24,
            command=self.on_toggle
        )
        self.chk.pack(side="left", padx=(10, 5), pady=6)

        try:
            size_kb = file_path.stat().st_size / 1024
            size_str = f"{size_kb:.1f} KB" if size_kb < 1024 else f"{size_kb / 1024:.2f} MB"
        except Exception:
            size_str = "不明"

        self.lbl_name = ctk.CTkLabel(
            self.frame,
            text=file_path.name,
            font=ui_font(size=12, weight="bold"),
            anchor="w"
        )
        self.lbl_name.pack(side="left", padx=5, pady=6)

        if self.is_encrypted:
            self.lbl_enc = ctk.CTkLabel(
                self.frame,
                text="🔒 暗号化",
                font=ui_font(size=11, weight="bold"),
                text_color="#FFB74D",
                fg_color="#4A3520",
                corner_radius=4,
                padx=6,
                pady=1
            )
            self.lbl_enc.pack(side="left", padx=(2, 4), pady=6)

        self.lbl_path = ctk.CTkLabel(
            self.frame,
            text=f"({size_str}) - {file_path.parent}",
            font=ui_font(size=11),
            text_color="gray",
            anchor="w"
        )
        self.lbl_path.pack(side="left", padx=5, pady=6, fill="x", expand=True)

        self.btn_del = ctk.CTkButton(
            self.frame,
            text="×",
            width=28,
            height=24,
            fg_color="#D32F2F",
            hover_color="#9A0007",
            font=ui_font(size=13, weight="bold"),
            command=self.delete_self
        )
        self.btn_del.pack(side="right", padx=10, pady=6)

    def on_toggle(self):
        self.on_toggle_callback()

    def is_selected(self) -> bool:
        return self.var_checked.get()

    def set_selected(self, state: bool):
        self.var_checked.set(state)

    def delete_self(self):
        self.frame.destroy()
        self.on_delete_callback(self)

    def destroy_ui(self):
        self.frame.destroy()

class VBAExtractorApp(CTkDnD):
    """メインGUIアプリケーションクラス (2カラムレイアウト)"""
    def __init__(self):
        super().__init__()

        self.title("Excel VBA & UserForm Extractor")
        self.geometry("1120x760")
        self.minsize(980, 640)
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        # 起動時に全画面（ウィンドウ最大化）で表示
        try:
            self.state("zoomed")
        except Exception:
            try:
                self.attributes("-zoomed", True)
            except Exception:
                pass
        self.after(10, self._ensure_maximized)

        # F11キーで枠線なし完全全画面（フルスクリーン）の切替、Escキーで解除可能
        self.bind("<F11>", self._toggle_fullscreen)
        self.bind("<Escape>", lambda e: self.attributes("-fullscreen", False))

        self.file_items: List[FileListItem] = []
        self.output_directory: Path = (Path.home() / "Downloads").resolve()
        self.last_generated_zip: Optional[Path] = None

        self.create_widgets()
        self.setup_dnd()
        self.update_counts()

    def _ensure_maximized(self):
        """ウィンドウを確実に最大化（全画面）状態にする"""
        try:
            self.state("zoomed")
        except Exception:
            try:
                self.attributes("-zoomed", True)
            except Exception:
                pass

    def _toggle_fullscreen(self, event=None):
        """F11キーでタイトルバー非表示の完全全画面表示をトグル"""
        is_fullscreen = bool(self.attributes("-fullscreen"))
        self.attributes("-fullscreen", not is_fullscreen)

    def create_widgets(self):
        # ==========================================
        # 上部ヘッダー部（全幅）
        # ==========================================
        self.frame_header = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_header.pack(fill="x", padx=20, pady=(12, 8))

        self.lbl_title = ctk.CTkLabel(
            self.frame_header,
            text="Excel VBA & UserForm Extractor",
            font=ui_font(size=20, weight="bold")
        )
        self.lbl_title.pack(anchor="w")

        self.lbl_subtitle = ctk.CTkLabel(
            self.frame_header,
            text="Excel不要 / OLE2バイナリ高速解析 / パスワード暗号化ブックの復号抽出 / 日本語文字コード自動判定 / 成果物Zip自動生成",
            font=ui_font(size=12),
            text_color="gray"
        )
        self.lbl_subtitle.pack(anchor="w", pady=(2, 0))

        # ==========================================
        # 左右2カラムメインコンテナ
        # ==========================================
        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.pack(fill="both", expand=True, padx=20, pady=(0, 14))

        self.main_container.grid_columnconfigure(0, weight=5, uniform="col")
        self.main_container.grid_columnconfigure(1, weight=5, uniform="col")
        self.main_container.grid_rowconfigure(0, weight=1)

        # ------------------------------------------
        # 【左カラム】ファイル入力 & リスト管理エリア
        # ------------------------------------------
        self.frame_left = ctk.CTkFrame(self.main_container, corner_radius=10)
        self.frame_left.grid(row=0, column=0, sticky="nsew", padx=(0, 8), pady=0)

        # 左カラムタイトル
        self.lbl_col_left = ctk.CTkLabel(
            self.frame_left,
            text="1. 抽出対象ファイルを選択",
            font=ui_font(size=14, weight="bold"),
            anchor="w"
        )
        self.lbl_col_left.pack(fill="x", padx=14, pady=(12, 6))

        # ドラッグ＆ドロップ受付エリア
        self.drop_area = ctk.CTkFrame(
            self.frame_left,
            height=85,
            fg_color="#242424",
            border_width=2,
            border_color="#3B8ED0",
            corner_radius=8
        )
        self.drop_area.pack(padx=14, pady=(0, 8), fill="x")
        self.drop_area.pack_propagate(False)

        self.lbl_drop_main = ctk.CTkLabel(
            self.drop_area,
            text="ここに Excel ファイル (.xlsm / .xlsb / .xls) またはフォルダをドラッグ＆ドロップ",
            font=ui_font(size=12, weight="bold")
        )
        self.lbl_drop_main.pack(expand=True, pady=(10, 0))

        self.lbl_drop_sub = ctk.CTkLabel(
            self.drop_area,
            text="複数ファイル・サブフォルダの一括追加に対応（重複は自動除外）",
            font=ui_font(size=11),
            text_color="gray"
        )
        self.lbl_drop_sub.pack(expand=True, pady=(0, 10))

        # ファイル追加ボタンバー
        self.frame_add_buttons = ctk.CTkFrame(self.frame_left, fg_color="transparent")
        self.frame_add_buttons.pack(fill="x", padx=14, pady=(0, 6))

        self.btn_add_file = ctk.CTkButton(
            self.frame_add_buttons,
            text="＋ ファイル追加...",
            font=ui_font(size=12, weight="bold"),
            height=28,
            command=self.select_files
        )
        self.btn_add_file.pack(side="left", fill="x", expand=True, padx=(0, 4))

        self.btn_add_dir = ctk.CTkButton(
            self.frame_add_buttons,
            text="＋ フォルダ追加...",
            font=ui_font(size=12, weight="bold"),
            height=28,
            command=self.select_directory
        )
        self.btn_add_dir.pack(side="left", fill="x", expand=True, padx=(4, 0))

        # リストステータス & 選択操作バー
        self.frame_list_controls = ctk.CTkFrame(self.frame_left, fg_color="transparent")
        self.frame_list_controls.pack(fill="x", padx=14, pady=(2, 6))

        self.lbl_list_count = ctk.CTkLabel(
            self.frame_list_controls,
            text="登録: 0 件 (選択中: 0 件)",
            font=ui_font(size=12, weight="bold")
        )
        self.lbl_list_count.pack(side="left")

        self.btn_clear_list = ctk.CTkButton(
            self.frame_list_controls,
            text="リスト消去",
            width=70,
            height=24,
            font=ui_font(size=11),
            fg_color="#444444",
            hover_color="#555555",
            command=self.clear_all_items
        )
        self.btn_clear_list.pack(side="right")

        self.btn_deselect_all = ctk.CTkButton(
            self.frame_list_controls,
            text="全解除",
            width=55,
            height=24,
            font=ui_font(size=11),
            command=self.deselect_all
        )
        self.btn_deselect_all.pack(side="right", padx=4)

        self.btn_select_all = ctk.CTkButton(
            self.frame_list_controls,
            text="全選択",
            width=55,
            height=24,
            font=ui_font(size=11),
            command=self.select_all
        )
        self.btn_select_all.pack(side="right", padx=(0, 4))

        # ファイル一覧スクロールエリア（縦いっぱいに広がる）
        self.scroll_list = ctk.CTkScrollableFrame(self.frame_left, fg_color="#1E1E1E", corner_radius=6)
        self.scroll_list.pack(padx=14, pady=(0, 14), fill="both", expand=True)

        # ------------------------------------------
        # 【右カラム】設定・実行・進捗・ログ解析エリア
        # ------------------------------------------
        self.frame_right = ctk.CTkFrame(self.main_container, corner_radius=10)
        self.frame_right.grid(row=0, column=1, sticky="nsew", padx=(8, 0), pady=0)

        # 右カラムタイトル
        self.lbl_col_right = ctk.CTkLabel(
            self.frame_right,
            text="2. 保存先設定 & 抽出実行",
            font=ui_font(size=14, weight="bold"),
            anchor="w"
        )
        self.lbl_col_right.pack(fill="x", padx=14, pady=(12, 6))

        # 保存先 & パスワード設定ボックス
        self.frame_output = ctk.CTkFrame(self.frame_right, fg_color="#242424", corner_radius=8)
        self.frame_output.pack(padx=14, pady=(0, 10), fill="x")

        self.lbl_output = ctk.CTkLabel(self.frame_output, text="Zip保存先フォルダ:", font=ui_font(size=12, weight="bold"))
        self.lbl_output.grid(row=0, column=0, columnspan=3, padx=10, pady=(8, 2), sticky="w")

        self.entry_output = ctk.CTkEntry(self.frame_output, font=ui_font(size=12))
        self.entry_output.insert(0, str(self.output_directory))
        self.entry_output.grid(row=1, column=0, padx=(10, 6), pady=(0, 8), sticky="ew")

        self.btn_change_out = ctk.CTkButton(self.frame_output, text="変更...", width=80, height=28, font=ui_font(size=12), command=self.change_output_directory)
        self.btn_change_out.grid(row=1, column=1, padx=(0, 6), pady=(0, 8))

        self.btn_open_out = ctk.CTkButton(self.frame_output, text="保存先を開く", width=95, height=28, font=ui_font(size=12), fg_color="#2E7D32", hover_color="#1B5E20", command=self.open_output_directory)
        self.btn_open_out.grid(row=1, column=2, padx=(0, 10), pady=(0, 8))

        self.lbl_password = ctk.CTkLabel(
            self.frame_output,
            text="暗号化解除パスワード (任意・共通):",
            font=ui_font(size=12, weight="bold")
        )
        self.lbl_password.grid(row=2, column=0, columnspan=3, padx=10, pady=(2, 2), sticky="w")

        self.var_show_main_pw = False
        self.entry_password = ctk.CTkEntry(
            self.frame_output,
            font=ui_font(size=12),
            show="●",
            placeholder_text="暗号化ブック用パスワード（未入力でも実行時に個別入力できます）"
        )
        self.entry_password.grid(row=3, column=0, padx=(10, 6), pady=(0, 10), sticky="ew")

        self.btn_toggle_pw = ctk.CTkButton(
            self.frame_output,
            text="表示",
            width=80,
            height=28,
            font=ui_font(size=12),
            fg_color="#444444",
            hover_color="#555555",
            command=self.toggle_main_password_visibility
        )
        self.btn_toggle_pw.grid(row=3, column=1, padx=(0, 6), pady=(0, 10))

        self.btn_clear_pw = ctk.CTkButton(
            self.frame_output,
            text="クリア",
            width=95,
            height=28,
            font=ui_font(size=12),
            fg_color="#444444",
            hover_color="#555555",
            command=self.clear_main_password
        )
        self.btn_clear_pw.grid(row=3, column=2, padx=(0, 10), pady=(0, 10))

        self.frame_output.grid_columnconfigure(0, weight=1)

        # 実行ボタン
        self.btn_run = ctk.CTkButton(
            self.frame_right,
            text="選択したファイルを抽出してZipにまとめる",
            font=ui_font(size=14, weight="bold"),
            height=40,
            corner_radius=8,
            command=self.start_extraction_thread
        )
        self.btn_run.pack(padx=14, pady=(0, 6), fill="x")

        # 進捗プログレスバー
        self.progress_bar = ctk.CTkProgressBar(self.frame_right, height=12, corner_radius=6)
        self.progress_bar.pack(padx=14, pady=(2, 2), fill="x")
        self.progress_bar.set(0)

        # 詳細進行状況ラベル
        self.lbl_progress_detail = ctk.CTkLabel(
            self.frame_right,
            text="待機中 - 抽出対象ファイルを選択して実行してください",
            font=ui_font(size=11),
            text_color="#90CAF9",
            anchor="w"
        )
        self.lbl_progress_detail.pack(padx=16, pady=(0, 8), fill="x")

        # ログコンソールエリア
        self.frame_log_header = ctk.CTkFrame(self.frame_right, fg_color="transparent")
        self.frame_log_header.pack(fill="x", padx=14, pady=(0, 4))

        self.lbl_log = ctk.CTkLabel(
            self.frame_log_header,
            text="処理ログ / 解析ステータス",
            font=ui_font(size=12, weight="bold")
        )
        self.lbl_log.pack(side="left")

        self.btn_clear_log = ctk.CTkButton(
            self.frame_log_header,
            text="ログ消去",
            width=65,
            height=22,
            font=ui_font(size=11),
            fg_color="#333333",
            hover_color="#444444",
            command=self.clear_log
        )
        self.btn_clear_log.pack(side="right")

        self.txt_log = ctk.CTkTextbox(self.frame_right, font=mono_font(size=11), corner_radius=6)
        self.txt_log.pack(padx=14, pady=(0, 14), fill="both", expand=True)

    def clear_log(self):
        """ログコンソールをクリア"""
        self.txt_log.delete("1.0", tk.END)

    def setup_dnd(self):
        """ドラッグ＆ドロップターゲットのバインド登録（左側全体で受付）"""
        widgets = [self, self.drop_area, self.lbl_drop_main, self.lbl_drop_sub, self.frame_left, self.scroll_list]
        for w in widgets:
            try:
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>", self.on_drop)
            except Exception:
                pass

    def on_drop(self, event):
        raw_data = event.data
        if not raw_data:
            return

        raw_files = self.tk.splitlist(raw_data)
        collected_files: List[Path] = []
        for item in raw_files:
            # 空白を含むWindowsパスで付与される中括弧や引用符を除去
            cleaned_str = item.strip('{} "\'')
            if not cleaned_str:
                continue
            p = Path(cleaned_str).resolve()
            if p.is_file() and p.suffix.lower() in [".xlsm", ".xlsb", ".xls"]:
                collected_files.append(p)
            elif p.is_dir():
                sub_files = [sub_p for sub_p in p.iterdir() if sub_p.suffix.lower() in [".xlsm", ".xlsb", ".xls"]]
                collected_files.extend(sub_files)

        if not collected_files:
            messagebox.showwarning("警告", "ドロップされた項目内に有効なExcelファイル（.xlsm / .xlsb / .xls）が見つかりませんでした。")
            return

        self.add_files_to_list(collected_files)

    def add_files_to_list(self, paths: List[Path]):
        existing_paths = {item.file_path for item in self.file_items}
        added_count = 0
        encrypted_added = 0

        for p in paths:
            if p not in existing_paths:
                item = FileListItem(self.scroll_list, p, self.remove_item, self.update_counts)
                self.file_items.append(item)
                existing_paths.add(p)
                added_count += 1
                if item.is_encrypted:
                    encrypted_added += 1

        self.update_counts()
        enc_note = f" / 🔒暗号化: {encrypted_added} 件" if encrypted_added > 0 else ""
        self.log(f"[リスト追加] {added_count} 件のファイルを登録しました（重複スキップ: {len(paths) - added_count} 件{enc_note}）")

    def remove_item(self, item: FileListItem):
        if item in self.file_items:
            self.file_items.remove(item)
            self.update_counts()
            self.log(f"[リスト除外] {item.file_path.name}")

    def clear_all_items(self):
        for item in self.file_items:
            item.destroy_ui()
        self.file_items.clear()
        self.update_counts()
        self.log("[リスト消去] すべてのファイルをリストからクリアしました。")

    def select_all(self):
        for item in self.file_items:
            item.set_selected(True)
        self.update_counts()

    def deselect_all(self):
        for item in self.file_items:
            item.set_selected(False)
        self.update_counts()

    def update_counts(self):
        total = len(self.file_items)
        selected = sum(1 for item in self.file_items if item.is_selected())
        encrypted_sel = sum(1 for item in self.file_items if item.is_selected() and item.is_encrypted)
        enc_suffix = f" / 🔒{encrypted_sel} 件" if encrypted_sel > 0 else ""
        self.lbl_list_count.configure(text=f"登録ファイル: {total} 件 (選択中: {selected} 件{enc_suffix})")
        self.btn_run.configure(text=f"選択した {selected} 件のファイルを抽出・解析する")

    def toggle_main_password_visibility(self):
        self.var_show_main_pw = not self.var_show_main_pw
        self.entry_password.configure(show="" if self.var_show_main_pw else "●")
        self.btn_toggle_pw.configure(text="隠す" if self.var_show_main_pw else "表示")

    def clear_main_password(self):
        self.focus_set()
        self.entry_password.delete(0, tk.END)

    def select_files(self):
        files = filedialog.askopenfilenames(
            filetypes=[("Excel Files", "*.xlsm *.xlsb *.xls"), ("All Files", "*.*")]
        )
        if files:
            paths = [Path(f).resolve() for f in files]
            self.add_files_to_list(paths)

    def select_directory(self):
        d = filedialog.askdirectory()
        if d:
            dp = Path(d).resolve()
            files = [p for p in dp.iterdir() if p.suffix.lower() in [".xlsm", ".xlsb", ".xls"]]
            self.add_files_to_list(files)

    def change_output_directory(self):
        d = filedialog.askdirectory()
        if d:
            self.output_directory = Path(d).resolve()
            self.entry_output.delete(0, tk.END)
            self.entry_output.insert(0, str(self.output_directory))
            self.log(f"[保存先変更] {self.output_directory}")

    def open_output_directory(self):
        out_p = Path(self.entry_output.get().strip()).resolve()
        out_p.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            if self.last_generated_zip and self.last_generated_zip.exists():
                subprocess.run(["explorer", f"/select,{self.last_generated_zip}"], check=False)
            else:
                os.startfile(str(out_p))
        elif sys.platform == "darwin":
            subprocess.run(["open", str(out_p)], check=False)
        else:
            subprocess.run(["xdg-open", str(out_p)], check=False)

    # ==========================================
    # スレッドセーフなGUI更新ヘルパー
    # ==========================================
    def log(self, message: str):
        self.after(0, self._safe_log, message)

    def _safe_log(self, message: str):
        self.txt_log.insert(tk.END, message + "\n")
        self.txt_log.see(tk.END)

    def update_progress_status(self, progress: float, detail: str):
        self.after(0, self._safe_update_progress, progress, detail)

    def _safe_update_progress(self, progress: float, detail: str):
        self.progress_bar.set(max(0.0, min(1.0, progress)))
        self.lbl_progress_detail.configure(text=detail)

    def prompt_password_from_worker(
        self,
        file_name: str,
        error_message: str = "",
        allow_skip_all: bool = False
    ) -> Dict[str, Any]:
        """ワーカースレッドからスレッドセーフにパスワード入力ダイアログを表示して結果を待機"""
        done_event = threading.Event()
        holder: Dict[str, Any] = {
            "result": {"action": "skip", "password": "", "apply_to_all": False}
        }

        def _open_dialog():
            try:
                dlg = PasswordPromptDialog(
                    self,
                    file_name=file_name,
                    error_message=error_message,
                    allow_skip_all=allow_skip_all
                )
                self.wait_window(dlg)
                holder["result"] = dlg.result
            except Exception:
                holder["result"] = {"action": "skip", "password": "", "apply_to_all": False}
            finally:
                done_event.set()

        self.after(0, _open_dialog)
        done_event.wait()
        return holder["result"]

    # ==========================================
    # 抽出タスク管理
    # ==========================================
    def start_extraction_thread(self):
        selected_targets = [item.file_path for item in self.file_items if item.is_selected()]

        if not selected_targets:
            messagebox.showwarning("警告", "抽出対象のファイルが選択されていません。チェックボックスを確認してください。")
            return

        out_str = self.entry_output.get().strip()
        self.output_directory = Path(out_str).resolve()
        self.output_directory.mkdir(parents=True, exist_ok=True)
        initial_password = self.entry_password.get()

        self.btn_run.configure(state="disabled")
        self.btn_add_file.configure(state="disabled")
        self.btn_add_dir.configure(state="disabled")
        self.btn_select_all.configure(state="disabled")
        self.btn_deselect_all.configure(state="disabled")
        self.btn_clear_list.configure(state="disabled")
        self.entry_password.configure(state="disabled")
        self.btn_toggle_pw.configure(state="disabled")
        self.btn_clear_pw.configure(state="disabled")
        self.update_progress_status(0.0, "処理準備中...")

        t = threading.Thread(
            target=self.run_process_task,
            args=(selected_targets, initial_password),
            daemon=True
        )
        t.start()

    def run_process_task(self, target_files: List[Path], initial_password: str = ""):
        total_files = len(target_files)
        self.log(f"\n--- 抽出処理開始 (対象: {total_files} ファイル) ---")

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        staging_dir = self.output_directory / f"_temp_extract_{timestamp}"
        staging_dir.mkdir(parents=True, exist_ok=True)

        success_count = 0
        skipped_count = 0
        error_count = 0

        # バッチ内で共有する候補パスワード（入力済み共通パスワードを先頭に登録）
        session_passwords: List[str] = []
        if initial_password != "":
            session_passwords.append(initial_password)
        skip_all_encrypted = False

        try:
            for idx, target_file in enumerate(target_files, start=1):
                base_progress = (idx - 1) / total_files * 0.8
                file_slot = 0.8 / total_files
                self.update_progress_status(base_progress, f"[{idx}/{total_files}] 解析準備: {target_file.name}")
                self.log(f"\n[{idx}/{total_files}] 解析中: {target_file.name}")

                decrypted_bytes: Optional[bytes] = None

                # 1. 暗号化・パスワード保護の検知とメモリ上での復号処理
                if is_file_encrypted(target_file):
                    self.update_progress_status(base_progress, f"[{idx}/{total_files}] 暗号化を解除中: {target_file.name}")

                    # 登録済みパスワードおよびExcel内部標準キーを順番に試行
                    candidate_passwords = list(session_passwords)
                    if VELVET_SWEATSHOP_PASSWORD not in candidate_passwords:
                        candidate_passwords.append(VELVET_SWEATSHOP_PASSWORD)

                    decryption_fatal_error = False
                    for cand_pw in candidate_passwords:
                        try:
                            decrypted_bytes = decrypt_office_file(target_file, cand_pw)
                            if cand_pw == VELVET_SWEATSHOP_PASSWORD and cand_pw not in session_passwords:
                                self.log(f"  [🔓 自動復号] '{target_file.name}' をExcel標準保護キーで復号しました。")
                            else:
                                self.log(f"  [🔓 復号成功] '{target_file.name}' のパスワード保護を解除しました（メモリ上復号）。")
                            break
                        except InvalidKeyError:
                            continue
                        except Exception as dec_err:
                            self.log(f"  [エラー] '{target_file.name}' の復号処理に失敗しました: {dec_err}")
                            error_count += 1
                            decryption_fatal_error = True
                            break

                    if decryption_fatal_error:
                        self.update_progress_status(base_progress + file_slot, f"[{idx}/{total_files}] 復号エラー: {target_file.name}")
                        continue

                    # 既存候補で解除できなかった場合、対話ダイアログで入力受付
                    if decrypted_bytes is None:
                        if skip_all_encrypted:
                            self.log(f"  [🔒 スキップ] '{target_file.name}' (以降すべてスキップ指定により除外)")
                            self.update_progress_status(base_progress + file_slot, f"[{idx}/{total_files}] スキップ (暗号化): {target_file.name}")
                            skipped_count += 1
                            continue

                        has_more_files = idx < total_files
                        prompt_err = (
                            "共通パスワードでは解除できませんでした。このファイル用のパスワードを入力してください。"
                            if initial_password != ""
                            else ""
                        )

                        while decrypted_bytes is None:
                            self.update_progress_status(base_progress, f"[{idx}/{total_files}] パスワード入力待機中: {target_file.name}")
                            prompt_res = self.prompt_password_from_worker(
                                file_name=target_file.name,
                                error_message=prompt_err,
                                allow_skip_all=has_more_files
                            )
                            action = prompt_res.get("action", "skip")

                            if action == "skip_all":
                                skip_all_encrypted = True
                                self.log(f"  [🔒 スキップ] '{target_file.name}' および以降の未解除暗号化ファイルをスキップします。")
                                skipped_count += 1
                                break
                            if action != "submit":
                                self.log(f"  [🔒 スキップ] '{target_file.name}' のパスワード解除がスキップされました。")
                                skipped_count += 1
                                break

                            entered_pw = prompt_res.get("password", "")
                            if entered_pw == "":
                                prompt_err = "パスワードが空欄です。パスワードを入力するか「スキップ」を選択してください。"
                                continue

                            self.update_progress_status(base_progress, f"[{idx}/{total_files}] パスワード検証中: {target_file.name}")
                            try:
                                decrypted_bytes = decrypt_office_file(target_file, entered_pw)
                                if prompt_res.get("apply_to_all", False) and entered_pw not in session_passwords:
                                    session_passwords.append(entered_pw)
                                self.log(f"  [🔓 復号成功] '{target_file.name}' のパスワード保護を解除しました（メモリ上復号）。")
                            except InvalidKeyError:
                                self.log(f"  [⚠ パスワード不一致] '{target_file.name}' のパスワードが正しくありません。")
                                prompt_err = "パスワードが正しくありません。もう一度入力してください。"
                            except Exception as dec_err:
                                self.log(f"  [エラー] '{target_file.name}' の復号処理に失敗しました: {dec_err}")
                                error_count += 1
                                decryption_fatal_error = True
                                break

                        if decryption_fatal_error or decrypted_bytes is None:
                            self.update_progress_status(base_progress + file_slot, f"[{idx}/{total_files}] スキップ (暗号化): {target_file.name}")
                            continue

                try:
                    res = self.extract_single_file(
                        target_file,
                        staging_dir,
                        progress_callback=lambda p_ratio, sub_msg: self.update_progress_status(
                            base_progress + (file_slot * p_ratio),
                            f"[{idx}/{total_files}] {target_file.name}: {sub_msg}"
                        ),
                        decrypted_bytes=decrypted_bytes
                    )
                    if res:
                        success_count += 1
                    else:
                        skipped_count += 1
                except Exception as e:
                    self.log(f"  [エラー発生] {target_file.name}: {e}")
                    error_count += 1

                self.update_progress_status(base_progress + file_slot, f"[{idx}/{total_files}] 完了: {target_file.name}")

            # 2. 成果物のZIPアーカイブ圧縮
            self.update_progress_status(0.82, "抽出成果物を検索中...")
            all_staging_files: List[Path] = []
            for root, _, files in os.walk(staging_dir):
                for f in files:
                    all_staging_files.append(Path(root) / f)

            if not all_staging_files:
                self.log("\n[注意] 抽出されたファイルが存在しないため、ZIPアーカイブの作成をスキップします。")
                self.last_generated_zip = None
            else:
                self.log(f"\n[ZIP圧縮] 成果物 ({len(all_staging_files)} ファイル) をアーカイブ化中...")
                zip_filename = f"VBA抽出成果物_{timestamp}.zip"
                zip_dest_path = self.output_directory / zip_filename

                total_zip_files = len(all_staging_files)
                with zipfile.ZipFile(zip_dest_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                    for z_idx, full_path in enumerate(all_staging_files, start=1):
                        arcname = full_path.relative_to(staging_dir)
                        zf.write(full_path, arcname)
                        zip_prog = 0.82 + (0.17 * (z_idx / total_zip_files))
                        self.update_progress_status(zip_prog, f"ZIP圧縮中 ({z_idx}/{total_zip_files}): {full_path.name}")

                self.last_generated_zip = zip_dest_path

            self.update_progress_status(1.0, f"完了: 成功 {success_count} 件 / スキップ {skipped_count} 件 / エラー {error_count} 件")
            self.log("\n==========================================")
            self.log("すべての処理が完了しました！")
            self.log(f"結果サマリー: 成功 {success_count} 件 / スキップ {skipped_count} 件 / エラー {error_count} 件")
            if self.last_generated_zip:
                self.log(f"Zipアーカイブ: {self.last_generated_zip}")
            self.log("==========================================")

        finally:
            if staging_dir.exists():
                shutil.rmtree(staging_dir, ignore_errors=True)

        self.after(0, self.finish_process_task, success_count, skipped_count, error_count)

    def finish_process_task(self, success_cnt: int, skip_cnt: int, err_cnt: int):
        self.btn_run.configure(state="normal")
        self.btn_add_file.configure(state="normal")
        self.btn_add_dir.configure(state="normal")
        self.btn_select_all.configure(state="normal")
        self.btn_deselect_all.configure(state="normal")
        self.btn_clear_list.configure(state="normal")
        self.entry_password.configure(state="normal")
        self.btn_toggle_pw.configure(state="normal")
        self.btn_clear_pw.configure(state="normal")

        msg_body = f"抽出処理が完了しました。\n\n・成功: {success_cnt} 件\n・スキップ（マクロなし・未解除等）: {skip_cnt} 件\n・エラー: {err_cnt} 件\n"
        if self.last_generated_zip and self.last_generated_zip.exists():
            msg_body += f"\n保存先Zip: {self.last_generated_zip.name}\nフォルダ: {self.output_directory}\n\n「保存先を開く」ボタンから確認できます。"
        else:
            msg_body += "\n抽出可能なコンポーネントがありませんでした。"

        messagebox.showinfo("処理完了", msg_body)

    def extract_single_file(
        self,
        target_file: Path,
        base_dir: Path,
        progress_callback=None,
        decrypted_bytes: Optional[bytes] = None
    ) -> bool:
        """単一ファイルの解析・抽出（暗号化復号済みバイト列対応・高速化＆高精度文字判定）"""
        if progress_callback:
            progress_callback(0.1, "VBAコンテナ読み込み中...")

        project_dir = base_dir / target_file.stem
        project_dir.mkdir(parents=True, exist_ok=True)

        is_legacy_xls = target_file.suffix.lower() == ".xls"
        vba_bin_path = project_dir / "vbaProject.bin"

        ole = None
        vba_parser = None
        try:
            if decrypted_bytes is not None:
                # 復号済みデータが ZIP (OOXML: .xlsm / .xlsb) か OLE2 (.xls) かを自動判別
                if zipfile.is_zipfile(io.BytesIO(decrypted_bytes)):
                    vba_bin_data = extract_vba_bin_from_zip(decrypted_bytes)
                    if vba_bin_data is None:
                        self.log("  [スキップ] 有効なVBAプロジェクト（vbaProject.bin）が見つかりません。")
                        return False
                    with open(vba_bin_path, "wb") as f:
                        f.write(vba_bin_data)
                    try:
                        ole = olefile.OleFileIO(str(vba_bin_path))
                    except Exception as e:
                        self.log(f"  [エラー] OLE2コンテナ読み込み失敗: {e}")
                        return False
                    vba_parser = VBA_Parser(filename=str(vba_bin_path))
                else:
                    # 旧形式 .xls は復号済みブック本体をディスクに残さずメモリ上で直接解析
                    try:
                        ole = olefile.OleFileIO(decrypted_bytes)
                    except Exception as e:
                        self.log(f"  [エラー] 復号済みOLE2コンテナ読み込み失敗: {e}")
                        return False
                    vba_parser = VBA_Parser(filename=target_file.name, data=decrypted_bytes)
            elif is_legacy_xls:
                # 非暗号化 .xls は直接 OLE2 コンテナとして扱う
                try:
                    ole = olefile.OleFileIO(str(target_file))
                except Exception as e:
                    self.log(f"  [エラー] OLE2コンテナ読み込み失敗: {e}")
                    return False
                vba_parser = VBA_Parser(filename=str(target_file))
            else:
                # 非暗号化 .xlsm / .xlsb は ZIP コンテナから vbaProject.bin を抽出
                vba_bin_data = extract_vba_bin_from_zip(target_file)
                if vba_bin_data is None:
                    self.log("  [スキップ] 有効なVBAプロジェクト（vbaProject.bin）が見つかりません。")
                    return False
                with open(vba_bin_path, "wb") as f:
                    f.write(vba_bin_data)
                try:
                    ole = olefile.OleFileIO(str(vba_bin_path))
                except Exception as e:
                    self.log(f"  [エラー] OLE2コンテナ読み込み失敗: {e}")
                    return False
                vba_parser = VBA_Parser(filename=str(vba_bin_path))
            if not vba_parser.detect_vba_macros():
                self.log("  [スキップ] VBAマクロが検出されませんでした。")
                return False

            if progress_callback:
                progress_callback(0.3, "マクロ展開中...")

            # PROJECT ストリームおよび OLE ストレージ構造からモジュール種別を事前検出
            project_type_map = parse_project_stream(ole)
            form_storage_names = find_form_storages(ole)

            components: Dict[str, List[Dict[str, Any]]] = {
                "modules": [],
                "forms": [],
                "classes": [],
                "documents": []
            }
            form_names: Set[str] = set()

            raw_macros = list(vba_parser.extract_macros())
            total_macros = len(raw_macros)
            self.log(f"  [検出] {total_macros} 個のVBAマクロストリームを発見")

            for idx, (subfilename, stream_path, vba_filename, vba_code) in enumerate(raw_macros, start=1):
                if vba_filename is not None:
                    if isinstance(vba_filename, bytes):
                        vba_name_str = vba_filename.decode("utf-8", errors="replace")
                    else:
                        vba_name_str = str(vba_filename)
                    raw_name = Path(vba_name_str).name
                else:
                    raw_name = f"component_{idx}"

                cleaned_filename = safe_filename(raw_name, fallback=f"component_{idx}")
                lower_name = cleaned_filename.lower()

                if progress_callback:
                    p_ratio = 0.3 + (0.4 * (idx / max(1, total_macros)))
                    progress_callback(p_ratio, f"モジュール解析中 ({idx}/{total_macros}): {cleaned_filename}")

                # 日本語 Shift_JIS (CP932) 自動判定 & 文字化け自動復元
                code_text = smart_decode_vba(vba_code)

                # ==========================================
                # モジュール種別の高精度判定 (優先順位の厳格化)
                # ==========================================
                stream_str = str(stream_path or "").lower()
                first_lines = code_text[:1500].lower()

                # 1. PROJECT ストリームの明示的定義（最優先・MS-OVBA標準仕様）
                if lower_name in project_type_map:
                    comp_category = project_type_map[lower_name]
                # 2. OLE ストレージ内に 'f' / 'o' が存在するフォーム
                elif any(lower_name == s.lower() for s in form_storage_names):
                    comp_category = "forms"
                # 3. ドキュメント（ワークブック / ワークシート）
                elif 'vb_base = "0{ffffffff' in first_lines or "document" in stream_str:
                    comp_category = "documents"
                # 4. ユーザーフォーム（CLSID / VB_Base属性 / ストリーム名）
                elif (
                    'vb_base = "0{' in first_lines
                    or "c62a69f0-16dc-11ce-9e98-00aa00574a4f" in first_lines
                    or "form" in stream_str
                ):
                    comp_category = "forms"
                # 5. クラスモジュール (VB_Creatable / VB_Exposed)
                elif "vb_creatable = false" in first_lines or "vb_exposed = true" in first_lines:
                    comp_category = "classes"
                # 6. デフォルトは標準モジュール
                else:
                    comp_category = "modules"

                if comp_category == "forms":
                    form_names.add(cleaned_filename)

                cfg = CATEGORY_CONFIG[comp_category]
                category_dir = project_dir / cfg["dir_name"]
                category_dir.mkdir(parents=True, exist_ok=True)

                target_filepath = category_dir / f"{cleaned_filename}{cfg['ext']}"
                with open(target_filepath, "w", encoding="utf-8", errors="replace") as f:
                    f.write(code_text)

                components[comp_category].append({
                    "name": cleaned_filename,
                    "category": comp_category,
                    "category_label": cfg["label"],
                    "stream_path": stream_path,
                    "lines": len(code_text.splitlines()),
                    "output_file": str(target_filepath.relative_to(project_dir))
                })

            if progress_callback:
                progress_callback(0.75, "ユーザーフォーム構造を解析中...")

            # ストレージ構造から検出されたフォームも確実に対象に含める
            for s_name in form_storage_names:
                if not any(f.lower() == s_name.lower() for f in form_names):
                    form_names.add(s_name)

            forms_metadata = []
            for form_name in sorted(list(form_names)):
                form_meta = parse_form_stream(ole, form_name)
                forms_metadata.append(form_meta)

            if progress_callback:
                progress_callback(0.9, "サマリーレポート生成中...")

            # 構造定義JSONの生成 (日本語ファイル名)
            metadata_path = project_dir / "プロジェクト構成情報.json"
            full_manifest = {
                "source_file": target_file.name,
                "was_encrypted": decrypted_bytes is not None,
                "components": components,
                "forms_analysis": forms_metadata
            }
            with open(metadata_path, "w", encoding="utf-8") as f:
                json.dump(full_manifest, f, indent=2, ensure_ascii=False)

            # Markdownサマリーの生成 (テーブル形式・MD022/MD032完全準拠)
            summary_md_path = project_dir / "抽出サマリー.md"
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            enc_status_str = "パスワード保護解除済み（メモリ上復号）" if decrypted_bytes is not None else "なし"

            total_components = sum(len(items) for items in components.values())
            breakdown_parts = [
                f"{CATEGORY_CONFIG[cat]['label']}: {len(items)} 件"
                for cat, items in components.items()
            ]
            breakdown_str = " / ".join(breakdown_parts)

            md_lines: List[str] = []
            # MD041: Top-level heading
            md_lines.append(f"# VBA抽出・解析サマリー: {target_file.name}")
            md_lines.append("")
            # MD022: Blank line before heading
            md_lines.append("## 概要")
            md_lines.append("")
            # Markdown Table (MD032: Surrounded by blank lines)
            md_lines.append("| 項目 | 内容 |")
            md_lines.append("| :--- | :--- |")
            md_lines.append(f"| 対象ファイル | `{target_file.name}` |")
            md_lines.append(f"| 暗号化保護 | {enc_status_str} |")
            md_lines.append(f"| 抽出日時 | {now_str} |")
            md_lines.append(f"| 検出コンポーネント総数 | {total_components} 件 |")
            md_lines.append(f"| 内訳 | {breakdown_str} |")
            md_lines.append("")

            md_lines.append("## 1. 検出コンポーネント一覧")
            md_lines.append("")

            all_items: List[Tuple[str, Dict[str, Any]]] = []
            for cat in ["modules", "forms", "classes", "documents"]:
                for item in components[cat]:
                    all_items.append((cat, item))

            if not all_items:
                md_lines.append("検出されたコンポーネントはありません。")
                md_lines.append("")
            else:
                md_lines.append("| 種別 | モジュール名 | 行数 | 保存先ファイルパス |")
                md_lines.append("| :--- | :--- | :---: | :--- |")
                for cat, item in all_items:
                    label = CATEGORY_CONFIG[cat]["label"]
                    md_lines.append(f"| {label} | `{item['name']}` | {item['lines']} 行 | `{item['output_file']}` |")
                md_lines.append("")

            md_lines.append("## 2. ユーザーフォーム構造解析")
            md_lines.append("")

            if not forms_metadata:
                md_lines.append("ユーザーフォームは検出されませんでした。")
                md_lines.append("")
            else:
                for fm in forms_metadata:
                    md_lines.append(f"### フォーム: `{fm['form_name']}`")
                    md_lines.append("")
                    md_lines.append("#### 配置コントロール一覧")
                    md_lines.append("")
                    if not fm["controls"]:
                        md_lines.append("コントロールは検出されませんでした。")
                        md_lines.append("")
                    else:
                        md_lines.append("| No | コントロール種別 | CLSID |")
                        md_lines.append("| :-: | :--- | :--- |")
                        for c_idx, c in enumerate(fm["controls"], start=1):
                            md_lines.append(f"| {c_idx} | {c['type']} | `{c['clsid']}` |")
                        md_lines.append("")

                    md_lines.append("#### 検出文字列・キャプション")
                    md_lines.append("")
                    if not fm["strings_detected"]:
                        md_lines.append("検出された文字列はありません。")
                        md_lines.append("")
                    else:
                        md_lines.append("| No | 検出文字列・識別子 |")
                        md_lines.append("| :-: | :--- |")
                        for s_idx, text_str in enumerate(fm["strings_detected"][:50], start=1):
                            # マークダウンテーブル用の安全なエスケープ
                            escaped_text = text_str.replace("|", "\\|").replace("\r", " ").replace("\n", " ").strip()
                            md_lines.append(f"| {s_idx} | {escaped_text} |")
                        md_lines.append("")

            with open(summary_md_path, "w", encoding="utf-8") as f:
                f.write("\n".join(md_lines))

            self.log(
                f"  [完了] 標準モジュール: {len(components['modules'])}, "
                f"ユーザーフォーム: {len(components['forms'])}, "
                f"クラスモジュール: {len(components['classes'])}, "
                f"シート・ブック: {len(components['documents'])}"
            )
            return True

        finally:
            if ole is not None:
                try:
                    ole.close()
                except Exception:
                    pass
            if vba_parser is not None:
                try:
                    vba_parser.close()
                except Exception:
                    pass

# ==========================================
# エントリーポイント
# ==========================================
if __name__ == "__main__":
    app = VBAExtractorApp()
    app.mainloop()
