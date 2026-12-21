# -*- coding: utf-8 -*-
"""
Native Windows Desktop GUI (Tkinter) for Quản Lý Lớp Học.
Designed to package cleanly into a standalone Windows .exe via PyInstaller.
"""

import datetime
import os
import re
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, ttk
from typing import List
import webbrowser

# Ensure core imports work both in source mode and PyInstaller frozen mode
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = APP_DIR

if BUNDLE_DIR not in sys.path:
    sys.path.insert(0, BUNDLE_DIR)

from core.docx_merger import build_weekly_docx
from core.exam_generator import generate_exams, inspect_exam_template
from core.invitation_merger import build_invitations_docx, parse_student_list_excel
from core.lbg_generator import (
    LbgSlotRow,
    build_lbg_preview_rows,
    generate_lbg_docx,
    is_lbg_data_cached,
    parse_lbg_template_slots,
    suggest_week_dates,
)
from core.license_manager import (
    check_saved_license,
    extract_key_string,
    get_machine_hwid,
    save_activated_license,
)
from core.updater import (
    APP_AUTHOR,
    APP_CHANGELOG,
    APP_DISPLAY_NAME,
    APP_RELEASE_DATE,
    APP_VERSION,
    apply_exe_update,
    check_for_updates,
    compare_versions,
    download_update_file,
    get_runtime_mode_label,
    is_newer_version,
    load_update_url,
    pick_download_target,
)

FONT_KEEP_TEMPLATE = "Giữ nguyên theo mẫu"


def get_system_fonts() -> List[str]:
    """Return sorted list of installed system fonts (with common Vietnamese fonts prioritized)."""
    try:
        raw = [f.strip() for f in tkfont.families() if f and not f.startswith("@")]
    except Exception:
        raw = []
    seen = set()
    unique: List[str] = []
    for name in raw:
        key = name.lower()
        if key not in seen:
            seen.add(key)
            unique.append(name)

    priority = [
        "Times New Roman",
        "Arial",
        "Calibri",
        "Tahoma",
        "Segoe UI",
        "Cambria",
        "Verdana",
        "Georgia",
    ]
    by_lower = {f.lower(): f for f in unique}
    top: List[str] = []
    top_keys = set()
    for p in priority:
        actual = by_lower.get(p.lower())
        if actual:
            top.append(actual)
            top_keys.add(actual.lower())

    rest = sorted((f for f in unique if f.lower() not in top_keys), key=str.lower)
    return [FONT_KEEP_TEMPLATE] + top + rest


def get_default_docs_dir() -> str:
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    return docs if os.path.isdir(docs) else APP_DIR


def get_default_subjects_root() -> str:
    candidates = [
        os.path.join(os.path.expanduser("~"), "Documents", "26.27 Giáo án word 4 HT"),
        os.path.join(os.path.expanduser("~"), "Downloads", "26.27 Giáo án word 4 HT"),
    ]
    for c in candidates:
        if os.path.isdir(c):
            return c
    return get_default_docs_dir()


def find_subject_files_for_week(root_dir: str, week_num: int) -> List[str]:
    if not root_dir or not os.path.isdir(root_dir):
        return []
    pat = re.compile(rf"(?:tuần|tuan)\s*0?{week_num}(?:\D|$)", re.IGNORECASE)
    found: List[str] = []
    for root, _, files in os.walk(root_dir):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$") and pat.search(f):
                found.append(os.path.join(root, f))
    return sorted(found)


class AutoGiaoAnApp(tk.Tk):
    def __init__(self):
        # Enable DPI awareness & AppUserModelID BEFORE creating the Tk window to prevent scaling jitter
        try:
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
        try:
            from ctypes import windll
            windll.shell32.SetCurrentProcessExplicitAppUserModelID("NguyenThanh.AutoGhepGiaoAnTuan.1")
        except Exception:
            pass

        super().__init__()
        self.title("Quản Lý Lớp Học")
        sw = max(800, self.winfo_screenwidth())
        sh = max(600, self.winfo_screenheight())
        init_w = min(1280, max(780, sw - 40))
        init_h = min(800, max(560, sh - 60))
        pos_x = max(0, (sw - init_w) // 2)
        pos_y = max(0, (sh - init_h) // 2 - 15)
        self.geometry(f"{init_w}x{init_h}+{pos_x}+{pos_y}")
        self.minsize(780, 560)
        self.configure(bg="#efe6d2")
        self._base_w = 1280
        self._base_h = 800
        self._ui_scale = 1.0
        self._resize_after_id = None
        self._font_cache = {}
        self._bank_qr_lbl = None
        self._bank_qr_img_full = None
        self._bank_qr_img_compact = None
        self._hicon_small = None
        self._hicon_big = None
        self._apply_window_icon()

        self.docs_dir = get_default_docs_dir()
        self.manual_subject_files: List[str] = []
        self.last_output_path: str = ""

        # Tkinter variables
        self.var_week = tk.IntVar(value=2)
        default_tpl = os.path.join(self.docs_dir, "TUAN 1 - 2026-2027.docx")
        self.var_template = tk.StringVar(value=default_tpl if os.path.exists(default_tpl) else "")
        self.var_lbg = tk.StringVar(value="")
        self.var_subjects_dir = tk.StringVar(value=get_default_subjects_root())
        self.var_output = tk.StringVar(value="")

        self.var_norm_headers = tk.BooleanVar(value=True)
        self.var_incl_appendix = tk.BooleanVar(value=True)
        self.var_incl_daoduc = tk.BooleanVar(value=False)
        self.var_fix_tkb = tk.BooleanVar(value=False)
        self.var_status = tk.StringVar(value="Sẵn sàng. Bấm 'TẠO GIÁO ÁN TUẦN' để ghép file Word.")

        self.system_fonts = get_system_fonts()
        self.var_lbg_font = tk.StringVar(value=FONT_KEEP_TEMPLATE)
        self.var_tm_font = tk.StringVar(value=FONT_KEEP_TEMPLATE)

        # Tab 2 (Làm Thư Mời) variables
        self.last_tm_output_path: str = ""
        self.var_tm_template = tk.StringVar(value="")
        self.var_tm_excel = tk.StringVar(value="")
        self.var_tm_output = tk.StringVar(value=os.path.join(self.docs_dir, "Thu_Moi_Hoan_Chinh.docx"))
        self.var_tm_class = tk.StringVar(value="")
        self.var_tm_hour = tk.StringVar(value="...")
        self.var_tm_minute = tk.StringVar(value="...")
        self.var_tm_issue_day = tk.StringVar(value="...")
        self.var_tm_issue_month = tk.StringVar(value="...")
        self.var_tm_issue_year = tk.StringVar(value="...")
        self.var_tm_meet_day = tk.StringVar(value="...")
        self.var_tm_meet_month = tk.StringVar(value="...")
        self.var_tm_meet_year = tk.StringVar(value="...")
        self.var_tm_meet_weekday = tk.StringVar(value="Theo mẫu")
        self.var_tm_school_year = tk.StringVar(value="...")
        self.var_tm_address = tk.StringVar(value="")
        self.var_tm_bold_name = tk.BooleanVar(value=True)
        self.var_tm_status = tk.StringVar(
            value="Sẵn sàng. Chọn 1. Mẫu Thư mời (.docx) và 2. Danh sách học sinh (.xlsx) để xuất hàng loạt."
        )

        # Tab 2 (Lịch Báo Giảng) variables
        self.last_lich_output_path: str = ""
        self.lich_preview_rows: List[LbgSlotRow] = []
        default_lich_tpl = os.path.join(BUNDLE_DIR, "assets", "templates", "LBG_Mau.docx")
        if not os.path.exists(default_lich_tpl):
            fallback_t18 = os.path.join(self.docs_dir, "TUAN 18 - 2026-2027 (Hoan Chinh).docx")
            default_lich_tpl = fallback_t18 if os.path.exists(fallback_t18) else ""
        default_khdh = os.path.join(get_default_subjects_root(), "KHDH LỚP 4 TÍCH HỢP CẬP NHẬT ĐẦY ĐỦ.docx")
        mon18, fri18 = suggest_week_dates(18)

        self.var_lich_week = tk.IntVar(value=18)
        self.var_lich_day = tk.StringVar(value=f"{mon18.day:02d}")
        self.var_lich_month = tk.StringVar(value=f"{mon18.month:02d}")
        self.var_lich_year = tk.StringVar(value=str(mon18.year))
        self.var_lich_end_lbl = tk.StringVar(value=f"→ Thứ Sáu: {fri18:%d/%m/%Y}")
        self.var_lich_tpl = tk.StringVar(value=default_lich_tpl)
        self.var_lich_khdh = tk.StringVar(value=default_khdh if os.path.exists(default_khdh) else "")
        self.var_lich_output = tk.StringVar(value=os.path.join(self.docs_dir, "TUAN 18 - 2026-2027.docx"))
        self.var_lich_signer = tk.StringVar(value="Nguyễn Ngọc Vinh")
        self.var_lich_font = tk.StringVar(value=FONT_KEEP_TEMPLATE)
        self.var_lich_gvbm = tk.BooleanVar(value=True)
        self.var_lich_fill_dd_cn = tk.BooleanVar(value=False)
        self.var_lich_summary = tk.StringVar(value="Đang nạp dữ liệu...")
        self.var_lich_status = tk.StringVar(
            value="⏳ Đang nạp dữ liệu KHDH... Giao diện vẫn thao tác bình thường."
        )
        self._lich_req_id = 0
        self._last_subj_wrap = 580

        # Tab 3 (Làm Đề Thi) variables
        self.last_dt_output_dir: str = ""
        self.last_dt_first_file: str = ""
        self._dt_generated_files: List[dict] = []
        self.var_dt_mode = tk.StringVar(value="shuffle")
        self.var_dt_num_sets = tk.IntVar(value=4)
        self.var_dt_template = tk.StringVar(value="")
        self.dt_mc_bank_files: List[str] = []
        self.dt_essay_bank_files: List[str] = []
        self.var_dt_mc_bank = tk.StringVar(value="")
        self.var_dt_essay_bank = tk.StringVar(value="")
        self.var_dt_mc_count = tk.IntVar(value=0)
        self.var_dt_essay_count = tk.IntVar(value=0)
        self.var_dt_output_file = tk.StringVar(value=os.path.join(self.docs_dir, "Bo_De_Thi_Hoan_Chinh.docx"))
        self.var_dt_start_code = tk.IntVar(value=101)
        self.var_dt_font = tk.StringVar(value=FONT_KEEP_TEMPLATE)
        self.var_dt_shuffle_q = tk.BooleanVar(value=True)
        self.var_dt_shuffle_opt = tk.BooleanVar(value=True)
        self.var_dt_update_code = tk.BooleanVar(value=True)
        self.var_dt_summary = tk.StringVar(value="Chưa chọn mẫu đề thi")
        self.var_dt_status = tk.StringVar(
            value="Sẵn sàng. Chọn mẫu đề thi (.docx), chọn chế độ xáo trộn hoặc giữ nguyên mẫu và số bộ đề cần làm."
        )

        self.var_sys_clock = tk.StringVar(value="")
        self.license_info = None
        self.var_lic_badge = tk.StringVar(value="🔑 Bản quyền")
        self._update_dialog_open = False
        self._latest_update_manifest = None

        self._setup_styles()

        # Verify HWID-bound offline license before showing main workspace
        ok_lic, msg_lic, lic_info = check_saved_license()
        if not ok_lic:
            self.withdraw()
            activated_info = self._prompt_activation_dialog(init_msg=msg_lic, exit_on_cancel=True)
            if activated_info is None:
                self.after(0, self.destroy)
                return
            self.license_info = activated_info
            self.deiconify()
        else:
            self.license_info = lic_info

        if self.license_info is not None:
            self.var_lic_badge.set(f"🔑 {self.license_info.expiry_label}")

        self._build_ui()
        self._tick_clock()
        self.update_idletasks()
        self._apply_win32_icons()
        self.after(50, self._apply_win32_icons)
        self.scan_week()
        self.after(20, lambda: self.refresh_lichbg_week(auto_dates=True))
        self.after(30, self._check_update_on_startup)

    def _tick_clock(self):
        """Update live Windows system time, weekday, and date every second."""
        now = datetime.datetime.now()
        weekdays = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ Nhật"]
        wd = weekdays[now.weekday()]
        self.var_sys_clock.set(f"🕒 {now.strftime('%H:%M:%S')}  •  {wd}, {now.strftime('%d/%m/%Y')}")
        self.after(1000, self._tick_clock)

    def _apply_window_icon(self):
        """Set custom GA icon photo for Tk windows and child dialogs."""
        png_path = os.path.join(BUNDLE_DIR, "assets", "app_icon.png")
        if os.path.exists(png_path):
            try:
                self._app_icon_img = tk.PhotoImage(file=png_path)
                self.iconphoto(True, self._app_icon_img)
            except Exception:
                pass

    def _apply_win32_icons(self):
        """Explicitly bind crisp small & large HICONs via Win32 WM_SETICON for title bar and taskbar."""
        ico_path = os.path.join(BUNDLE_DIR, "assets", "app_icon.ico")
        if not os.path.exists(ico_path):
            return
        try:
            import ctypes
            u32 = ctypes.windll.user32
            u32.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
            u32.GetAncestor.restype = ctypes.c_void_p
            u32.LoadImageW.argtypes = [
                ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_uint,
                ctypes.c_int, ctypes.c_int, ctypes.c_uint,
            ]
            u32.LoadImageW.restype = ctypes.c_void_p
            u32.SendMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p]
            u32.SendMessageW.restype = ctypes.c_void_p

            top_hwnd = u32.GetAncestor(self.winfo_id(), 2) or self.winfo_id()
            if not self._hicon_small:
                self._hicon_small = u32.LoadImageW(None, ico_path, 1, 16, 16, 0x0010)
            if not self._hicon_big:
                self._hicon_big = u32.LoadImageW(None, ico_path, 1, 64, 64, 0x0010)

            WM_SETICON = 0x0080
            if self._hicon_small:
                u32.SendMessageW(top_hwnd, WM_SETICON, 0, self._hicon_small)
            if self._hicon_big:
                u32.SendMessageW(top_hwnd, WM_SETICON, 1, self._hicon_big)

            # Also update window class icons so Alt-Tab & taskbar fallbacks always match
            if hasattr(u32, "SetClassLongPtrW"):
                u32.SetClassLongPtrW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_void_p]
                u32.SetClassLongPtrW.restype = ctypes.c_void_p
                if self._hicon_small:
                    u32.SetClassLongPtrW(top_hwnd, -34, self._hicon_small)  # GCLP_HICONSM
                if self._hicon_big:
                    u32.SetClassLongPtrW(top_hwnd, -14, self._hicon_big)    # GCLP_HICON
        except Exception:
            pass

    def _load_ui_img(self, filename: str):
        path = os.path.join(BUNDLE_DIR, "assets", "ui", filename)
        if not os.path.exists(path):
            return None
        img = tk.PhotoImage(file=path)
        self._ui_images[filename] = img
        return img

    def _setup_styles(self):
        self._ui_images = {}
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#fbf7ec")
        style.configure("TLabel", background="#fffdf7", font=("Segoe UI", 10), foreground="#2c2419")
        style.configure("TCheckbutton", background="#fffdf7", font=("Segoe UI", 10), foreground="#2c2419")
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=26, borderwidth=0, background="#fffdf7", fieldbackground="#fffdf7", foreground="#2c2419")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#f5eede", foreground="#3d3222")

        # Load warm-cream 9-slice rounded PNG assets matching the reference dashboard UI
        img_tab_act = self._load_ui_img("chrome_tab_active.png")
        img_tab_idle = self._load_ui_img("chrome_tab_idle.png")
        img_tab_hov = self._load_ui_img("chrome_tab_hover.png")
        img_sheet = self._load_ui_img("sheet_white.png")
        img_hdr_pill = self._load_ui_img("header_pill.png")
        img_soft = self._load_ui_img("section_soft.png")
        img_tint = self._load_ui_img("card_tint.png")
        img_bank_card = self._load_ui_img("card_bank_white.png")
        img_status = self._load_ui_img("status_pill.png")
        img_pri = self._load_ui_img("btn_pri.png")
        img_pri_h = self._load_ui_img("btn_pri_hover.png")
        img_suc = self._load_ui_img("btn_suc.png")
        img_suc_h = self._load_ui_img("btn_suc_hover.png")
        img_sec = self._load_ui_img("btn_sec.png")
        img_sec_h = self._load_ui_img("btn_sec_hover.png")
        img_slate = self._load_ui_img("btn_slate.png")
        img_slate_h = self._load_ui_img("btn_slate_hover.png")
        img_dis = self._load_ui_img("btn_dis.png")
        img_entry = self._load_ui_img("entry.png")
        img_entry_f = self._load_ui_img("entry_focus.png")

        if img_sheet:
            style.element_create("SeamlessSheet.border", "image", img_sheet, border=16, padding=(14, 12), sticky="nsew")
            style.layout("SeamlessSheet.TFrame", [("SeamlessSheet.border", {"sticky": "nsew"})])
            style.configure("SeamlessSheet.TFrame", background="#efe6d2")

        if img_hdr_pill:
            style.element_create("HeaderPill.border", "image", img_hdr_pill, border=14, padding=(16, 10), sticky="nsew")
            style.layout("HeaderPill.TFrame", [("HeaderPill.border", {"sticky": "nsew"})])
            style.configure("HeaderPill.TFrame", background="#efe6d2")

        if img_soft:
            style.element_create("SoftSection.border", "image", img_soft, border=14, padding=(16, 12), sticky="nsew")
            style.layout("SoftSection.TFrame", [("SoftSection.border", {"sticky": "nsew"})])
            style.configure("SoftSection.TFrame", background="#fbf7ec")

        if img_tint:
            style.element_create("TintCard.border", "image", img_tint, border=12, padding=(8, 8), sticky="nsew")
            style.layout("TintCard.TFrame", [("TintCard.border", {"sticky": "nsew"})])
            style.configure("TintCard.TFrame", background="#fffdf7")

        if img_bank_card:
            style.element_create("BankCard.border", "image", img_bank_card, border=14, padding=(28, 14), sticky="nsew")
            style.layout("BankCard.TFrame", [("BankCard.border", {"sticky": "nsew"})])
            style.configure("BankCard.TFrame", background="#fffdf7")

        if img_status:
            style.element_create("StatusPill.border", "image", img_status, border=12, padding=(16, 8), sticky="nsew")
            style.layout("StatusPill.TFrame", [("StatusPill.border", {"sticky": "nsew"})])
            style.configure("StatusPill.TFrame", background="#fbf7ec")

        # Compact Chrome-connected tabs sitting seamlessly on #efe6d2 strip
        if img_tab_act and img_tab_idle:
            tab_states = [("selected", img_tab_act)]
            if img_tab_hov:
                tab_states.append(("active", "!selected", img_tab_hov))
            style.element_create(
                "ChromeTab.bg",
                "image",
                img_tab_idle,
                *tab_states,
                border=(22, 16, 22, 11),
                padding=(20, 7, 20, 7),
                sticky="nsew",
            )
            style.layout(
                "ChromeTab.TRadiobutton",
                [("ChromeTab.bg", {"sticky": "nswe", "children": [("Radiobutton.label", {"sticky": ""})]})],
            )
            style.configure(
                "ChromeTab.TRadiobutton",
                background="#efe6d2",
                font=("Segoe UI", 9, "bold"),
                foreground="#5c4f3d",
                compound="left",
            )
            style.map(
                "ChromeTab.TRadiobutton",
                foreground=[("selected", "#2c2419"), ("active", "#2c2419")],
            )

        # Rounded Buttons
        if img_sec and img_sec_h:
            sec_states = [("pressed", img_sec_h), ("active", img_sec_h)]
            if img_dis:
                sec_states.insert(0, ("disabled", img_dis))
            style.element_create("RoundedSecBtn.bg", "image", img_sec, *sec_states, border=10, padding=(10, 5), sticky="nsew")
            style.layout(
                "TButton",
                [("RoundedSecBtn.bg", {"sticky": "nswe", "children": [("Button.label", {"sticky": ""})]})],
            )
            style.configure("TButton", background="#fffdf7", font=("Segoe UI", 9, "bold"), foreground="#3d3222")
            style.map("TButton", foreground=[("disabled", "#8c7f6a")])

        if img_pri and img_pri_h and img_dis:
            style.element_create(
                "RoundedPriBtn.bg",
                "image",
                img_pri,
                ("disabled", img_dis),
                ("pressed", img_pri_h),
                ("active", img_pri_h),
                border=12,
                padding=(18, 8),
                sticky="nsew",
            )
            style.layout(
                "Primary.TButton",
                [("RoundedPriBtn.bg", {"sticky": "nswe", "children": [("Button.label", {"sticky": ""})]})],
            )
            style.configure("Primary.TButton", background="#fffdf7", font=("Segoe UI", 10, "bold"), foreground="#ffffff")
            style.map("Primary.TButton", foreground=[("disabled", "#6b5e4b")])

        if img_suc and img_suc_h and img_dis:
            style.element_create(
                "RoundedSucBtn.bg",
                "image",
                img_suc,
                ("disabled", img_dis),
                ("pressed", img_suc_h),
                ("active", img_suc_h),
                border=12,
                padding=(14, 8),
                sticky="nsew",
            )
            style.layout(
                "Success.TButton",
                [("RoundedSucBtn.bg", {"sticky": "nswe", "children": [("Button.label", {"sticky": ""})]})],
            )
            style.configure("Success.TButton", background="#fffdf7", font=("Segoe UI", 10, "bold"), foreground="#ffffff")
            style.map("Success.TButton", foreground=[("disabled", "#6b5e4b")])

        if img_slate and img_slate_h and img_dis:
            style.element_create(
                "RoundedSlateBtn.bg",
                "image",
                img_slate,
                ("disabled", img_dis),
                ("pressed", img_slate_h),
                ("active", img_slate_h),
                border=12,
                padding=(14, 8),
                sticky="nsew",
            )
            style.layout(
                "Slate.TButton",
                [("RoundedSlateBtn.bg", {"sticky": "nswe", "children": [("Button.label", {"sticky": ""})]})],
            )
            style.configure("Slate.TButton", background="#fffdf7", font=("Segoe UI", 9, "bold"), foreground="#ffffff")
            style.map("Slate.TButton", foreground=[("disabled", "#6b5e4b")])

        # Rounded Entries
        if img_entry and img_entry_f:
            style.element_create(
                "RoundedEntry.field",
                "image",
                img_entry,
                ("focus", img_entry_f),
                border=10,
                padding=(10, 5),
                sticky="nsew",
            )
            style.layout(
                "TEntry",
                [("RoundedEntry.field", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})],
            )
            style.configure("TEntry", background="#fffdf7")

        style.configure(
            "TCombobox",
            fieldbackground="#ffffff",
            background="#f5eede",
            foreground="#2c2419",
            bordercolor="#d6c9ae",
            lightcolor="#d6c9ae",
            darkcolor="#d6c9ae",
            arrowcolor="#3d3222",
            padding=(6, 4),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", "#ffffff")],
            foreground=[("readonly", "#2c2419")],
            selectbackground=[("readonly", "#ffffff")],
            selectforeground=[("readonly", "#2c2419")],
        )

    def _on_root_configure(self, event):
        if event.widget is not self:
            return
        if self._resize_after_id is not None:
            try:
                self.after_cancel(self._resize_after_id)
            except Exception:
                pass
        self._resize_after_id = self.after(45, self._apply_ui_scale)

    def _apply_ui_scale(self):
        self._resize_after_id = None
        if not self.winfo_exists():
            return
        w = self.winfo_width()
        h = self.winfo_height()
        if w <= 100 or h <= 100:
            return
        scale = max(0.74, min(1.36, min(w / self._base_w, h / self._base_h)))
        if abs(scale - self._ui_scale) < 0.025:
            return
        self._ui_scale = scale

        style = ttk.Style(self)
        s_9 = max(7, int(round(9 * scale)))
        s_10 = max(8, int(round(10 * scale)))
        s_95 = max(8, int(round(9.5 * scale)))
        style.configure("TLabel", font=("Segoe UI", s_10))
        style.configure("TCheckbutton", font=("Segoe UI", s_10))
        style.configure("TRadiobutton", font=("Segoe UI", s_95))
        style.configure("Treeview", font=("Segoe UI", s_9), rowheight=max(18, int(round(26 * scale))))
        style.configure("Treeview.Heading", font=("Segoe UI", s_9, "bold"))
        style.configure("ChromeTab.TRadiobutton", font=("Segoe UI", s_9, "bold"))
        style.configure("TButton", font=("Segoe UI", s_9, "bold"))
        style.configure("Primary.TButton", font=("Segoe UI", s_10, "bold"))
        style.configure("Success.TButton", font=("Segoe UI", s_9, "bold"))
        style.configure("Slate.TButton", font=("Segoe UI", s_9, "bold"))

        tv_height = 4 if scale < 0.82 else (5 if scale < 0.92 else (7 if scale < 1.12 else 9))

        def _walk(node):
            for child in node.winfo_children():
                if isinstance(child, tk.Toplevel):
                    continue
                if isinstance(child, ttk.Treeview):
                    try:
                        child.configure(height=tv_height)
                    except Exception:
                        pass
                elif isinstance(
                    child,
                    (
                        tk.Label,
                        tk.Button,
                        tk.Entry,
                        tk.Text,
                        tk.Checkbutton,
                        tk.Radiobutton,
                        ttk.Entry,
                        ttk.Combobox,
                        ttk.Spinbox,
                    ),
                ):
                    if child not in self._font_cache:
                        try:
                            f_spec = child.cget("font")
                            if f_spec:
                                f_obj = tkfont.Font(font=f_spec)
                                fam = f_obj.actual("family")
                                sz = abs(int(f_obj.actual("size")))
                                wt = f_obj.actual("weight")
                                sl = f_obj.actual("slant")
                                ul = bool(f_obj.actual("underline"))
                                styles = []
                                if wt == "bold":
                                    styles.append("bold")
                                if sl == "italic":
                                    styles.append("italic")
                                if ul:
                                    styles.append("underline")
                                self._font_cache[child] = (fam, max(7, sz), tuple(styles))
                            else:
                                self._font_cache[child] = None
                        except Exception:
                            self._font_cache[child] = None
                    cached = self._font_cache.get(child)
                    if cached is not None:
                        fam, base_sz, st_tuple = cached
                        new_sz = max(7, int(round(base_sz * scale)))
                        try:
                            child.configure(font=(fam, new_sz, *st_tuple) if st_tuple else (fam, new_sz))
                        except Exception:
                            pass
                _walk(child)

        _walk(self)

        # Scale Tab 5 VietQR image cleanly so it never overflows vertically on small windows
        if self._bank_qr_lbl is not None and self._bank_qr_lbl.winfo_exists():
            if scale < 0.88 and self._bank_qr_img_compact is not None:
                self._bank_qr_lbl.configure(image=self._bank_qr_img_compact)
            elif self._bank_qr_img_full is not None:
                self._bank_qr_lbl.configure(image=self._bank_qr_img_full)

    def _select_tab(self, tab_key: str):
        self.var_active_tab.set(tab_key)
        pages = {
            "lichbg": self.page_lichbg,
            "lbg": self.page_lbg,
            "dethi": self.page_dethi,
            "thumoi": self.page_thumoi,
            "thongtin": self.page_thongtin,
        }
        for key, page in pages.items():
            if key != tab_key:
                page.pack_forget()
        target = pages.get(tab_key, self.page_lichbg)
        target.pack(fill="both", expand=True)

    def _build_ui(self):
        # Top warm parchment container (#efe6d2)
        top_wrap = tk.Frame(self, bg="#efe6d2")
        top_wrap.pack(fill="x", padx=14, pady=(10, 0))

        # Top rounded header bar pill (similar to top group pill in reference dashboard)
        hdr_pill = ttk.Frame(top_wrap, style="HeaderPill.TFrame", padding=(14, 8))
        hdr_pill.pack(fill="x", pady=(0, 6))

        # Pack right-side status pills FIRST so they are never clipped when window is narrow
        clock_pill = ttk.Frame(hdr_pill, style="TintCard.TFrame", padding=(10, 4))
        clock_pill.pack(side="right", padx=(8, 0))
        tk.Label(
            clock_pill,
            textvariable=self.var_sys_clock,
            bg="#f5eede",
            fg="#78350f",
            font=("Segoe UI", 9, "bold"),
        ).pack()

        lic_pill = ttk.Frame(hdr_pill, style="TintCard.TFrame", padding=(9, 4))
        lic_pill.pack(side="right", padx=(8, 0))
        lbl_lic = tk.Label(
            lic_pill,
            textvariable=self.var_lic_badge,
            bg="#f5eede",
            fg="#166534",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        )
        lbl_lic.pack()
        lbl_lic.bind("<Button-1>", lambda _e: self._prompt_activation_dialog(init_msg="", exit_on_cancel=False))

        upd_pill = ttk.Frame(hdr_pill, style="TintCard.TFrame", padding=(9, 4))
        upd_pill.pack(side="right", padx=(8, 0))
        self.lbl_upd = tk.Label(
            upd_pill,
            text=f"🔄 Cập nhật (v{APP_VERSION})",
            bg="#f5eede",
            fg="#1d6fe8",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        )
        self.lbl_upd.pack()
        self.lbl_upd.bind("<Button-1>", lambda _e: self._on_click_update_pill())

        hdr_logo_path = os.path.join(BUNDLE_DIR, "assets", "header_logo.png")
        logo_path = hdr_logo_path if os.path.exists(hdr_logo_path) else os.path.join(BUNDLE_DIR, "assets", "app_icon.png")
        if os.path.exists(logo_path):
            img = tk.PhotoImage(file=logo_path)
            self._header_logo_img = img if logo_path == hdr_logo_path else img.subsample(8, 8)
            tk.Label(hdr_pill, image=self._header_logo_img, bg="#fffdf7").pack(side="left", padx=(0, 10))

        tk.Label(
            hdr_pill,
            text="CÔNG VIỆC GIÁO VIÊN",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left")

        hdr_sep = tk.Frame(hdr_pill, bg="#e2d7c1", width=1, height=18)
        hdr_sep.pack(side="left", padx=12)

        hdr_sub = tk.Label(
            hdr_pill,
            text="Làm Lịch báo giảng & Thư mời tự động",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 9),
        )
        hdr_sub.pack(side="left")

        def _on_hdr_resize(event):
            show_sub = event.width >= 960
            if show_sub and not hdr_sub.winfo_ismapped():
                hdr_sep.pack(side="left", padx=12)
                hdr_sub.pack(side="left")
            elif not show_sub and hdr_sub.winfo_ismapped():
                hdr_sub.pack_forget()
                hdr_sep.pack_forget()

        hdr_pill.bind("<Configure>", _on_hdr_resize)

        # Seamless Chrome-style compact tab strip sitting flush on the main cream sheet
        tab_strip = tk.Frame(top_wrap, bg="#efe6d2")
        tab_strip.pack(fill="x", padx=(14, 14), pady=0)

        self.var_active_tab = tk.StringVar(value="lichbg")
        self._tab_icon_lbg = self._load_ui_img("icon_lbg.png")
        self._tab_icon_dethi = self._load_ui_img("icon_dethi.png")
        self._tab_icon_thumoi = self._load_ui_img("icon_thumoi.png")
        self._tab_icon_thongtin = self._load_ui_img("icon_thongtin.png")

        self.btn_tab_lichbg = ttk.Radiobutton(
            tab_strip,
            text="  Lịch Báo Giảng",
            image=self._tab_icon_lbg,
            compound="left",
            variable=self.var_active_tab,
            value="lichbg",
            style="ChromeTab.TRadiobutton",
            command=lambda: self._select_tab("lichbg"),
        )
        self.btn_tab_lichbg.pack(side="left", padx=(0, 2), ipady=1)

        tk.Frame(tab_strip, bg="#cbbda0", width=1, height=16).pack(side="left", padx=4, pady=10)

        self.btn_tab_lbg = ttk.Radiobutton(
            tab_strip,
            text="  Giáo Án Tuần",
            image=self._tab_icon_lbg,
            compound="left",
            variable=self.var_active_tab,
            value="lbg",
            style="ChromeTab.TRadiobutton",
            command=lambda: self._select_tab("lbg"),
        )
        self.btn_tab_lbg.pack(side="left", padx=2, ipady=1)

        tk.Frame(tab_strip, bg="#cbbda0", width=1, height=16).pack(side="left", padx=4, pady=10)

        self.btn_tab_dethi = ttk.Radiobutton(
            tab_strip,
            text="  Làm Đề Thi",
            image=self._tab_icon_dethi,
            compound="left",
            variable=self.var_active_tab,
            value="dethi",
            style="ChromeTab.TRadiobutton",
            command=lambda: self._select_tab("dethi"),
        )
        self.btn_tab_dethi.pack(side="left", padx=2, ipady=1)

        tk.Frame(tab_strip, bg="#cbbda0", width=1, height=16).pack(side="left", padx=4, pady=10)

        self.btn_tab_thumoi = ttk.Radiobutton(
            tab_strip,
            text="  Thư Mời",
            image=self._tab_icon_thumoi,
            compound="left",
            variable=self.var_active_tab,
            value="thumoi",
            style="ChromeTab.TRadiobutton",
            command=lambda: self._select_tab("thumoi"),
        )
        self.btn_tab_thumoi.pack(side="left", padx=2, ipady=1)

        tk.Frame(tab_strip, bg="#cbbda0", width=1, height=16).pack(side="left", padx=4, pady=10)

        self.btn_tab_thongtin = ttk.Radiobutton(
            tab_strip,
            text="  Thông Tin",
            image=self._tab_icon_thongtin,
            compound="left",
            variable=self.var_active_tab,
            value="thongtin",
            style="ChromeTab.TRadiobutton",
            command=lambda: self._select_tab("thongtin"),
        )
        self.btn_tab_thongtin.pack(side="left", padx=(2, 0), ipady=1)

        # Unified seamless warm-cream sheet directly beneath the tab strip
        sheet = ttk.Frame(self, style="SeamlessSheet.TFrame", padding=(14, 12))
        sheet.pack(fill="both", expand=True, padx=14, pady=(0, 14))

        # Persistent Author & Zalo QR footer card packed at bottom of sheet
        self._build_author_footer(sheet, pack_side="bottom", pady=(8, 0), wrap_in_card=True)

        # Swappable Tab Pages Container inside the seamless cream sheet (no outer scrollbars)
        pages_host = tk.Frame(sheet, bg="#fbf7ec")
        pages_host.pack(fill="both", expand=True)

        self.page_lichbg = tk.Frame(pages_host, bg="#fbf7ec")
        self.page_lbg = tk.Frame(pages_host, bg="#fbf7ec")
        self.page_dethi = tk.Frame(pages_host, bg="#fbf7ec")
        self.page_thumoi = tk.Frame(pages_host, bg="#fbf7ec")
        self.page_thongtin = tk.Frame(pages_host, bg="#fbf7ec")
        self.page_lichbg.pack(fill="both", expand=True)
        self.bind("<Configure>", self._on_root_configure)

        # --- TAB 1: Làm LBG ---
        # Rounded Config Card strictly contained inside sheet
        card = ttk.Frame(self.page_lbg, style="SoftSection.TFrame", padding=(16, 12))
        card.pack(fill="x", pady=(0, 8))
        card.columnconfigure(0, minsize=185)
        card.columnconfigure(1, weight=1)
        card.columnconfigure(2, minsize=210)

        # Row 0: Week + Auto scan
        tk.Label(card, text="Tuần cần tạo:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", pady=3)
        week_row = tk.Frame(card, bg="#fffdf7")
        week_row.grid(row=0, column=1, columnspan=2, sticky="ew", pady=3)
        spin = ttk.Spinbox(week_row, from_=1, to=35, width=5, textvariable=self.var_week, font=("Segoe UI", 10, "bold"), command=self.scan_week)
        spin.pack(side="left")
        spin.bind("<Return>", lambda e: self.scan_week())
        ttk.Button(week_row, text="🔍 Quét tự động theo Tuần", command=self.scan_week).pack(side="left", padx=(10, 0))
        self.lbl_scan_summary = tk.Label(week_row, text="", bg="#fffdf7", fg="#15803d", font=("Segoe UI", 9, "bold"))
        self.lbl_scan_summary.pack(side="left", padx=(12, 0))
        ttk.Combobox(
            week_row,
            textvariable=self.var_lbg_font,
            values=self.system_fonts,
            state="readonly",
            width=22,
            font=("Segoe UI", 9),
        ).pack(side="right")
        tk.Label(week_row, text="Font chữ:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="right", padx=(10, 6))

        # Row 1: Template Week
        tk.Label(card, text="1. File Tuần mẫu (.docx):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(card, textvariable=self.var_template).grid(row=1, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(card, text="Chọn file...", command=self.browse_template).grid(row=1, column=2, sticky="ew", padx=(10, 0), pady=(3, 0))
        tk.Label(
            card,
            text="↳ Giữ nguyên bố cục, trang trí, bảng TKB, đầu/chân trang & chữ ký của file này làm chủ đạo cho file tiếp theo.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=2, column=1, columnspan=2, sticky="w", pady=(0, 3))

        # Row 3: LBG Week N
        tk.Label(card, text="2. Lịch báo giảng Tuần tiếp theo:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).grid(row=3, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(card, textvariable=self.var_lbg).grid(row=3, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(card, text="Chọn file...", command=self.browse_lbg).grid(row=3, column=2, sticky="ew", padx=(10, 0), pady=(3, 0))
        tk.Label(
            card,
            text="↳ Giữ nguyên nội dung Lịch báo giảng này và tự động phân phối, chèn ghép đúng bài & môn học từ Thứ Hai → Thứ Sáu.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=4, column=1, columnspan=2, sticky="w", pady=(0, 3))

        # Row 5: Subjects folder or manual multi-select (aligned cleanly within col 2 width)
        tk.Label(card, text="3. Thư mục / File môn học:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).grid(row=5, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(card, textvariable=self.var_subjects_dir).grid(row=5, column=1, sticky="ew", pady=3)
        subj_btns = tk.Frame(card, bg="#fffdf7")
        subj_btns.grid(row=5, column=2, sticky="ew", padx=(10, 0), pady=3)
        subj_btns.columnconfigure(0, weight=1)
        subj_btns.columnconfigure(1, weight=1)
        ttk.Button(subj_btns, text="Thư mục...", command=self.browse_subjects_dir).grid(row=0, column=0, sticky="ew", padx=(0, 3))
        ttk.Button(subj_btns, text="Chọn nhiều...", command=self.browse_subject_files).grid(row=0, column=1, sticky="ew", padx=(3, 0))

        # Row 6: Found subject files list (auto wraps inside card)
        tk.Label(card, text="Các file môn học sẽ ghép:", bg="#fffdf7", font=("Segoe UI", 9), fg="#6b5e4b").grid(row=6, column=0, sticky="nw", pady=(2, 3))
        self.lbl_subjects_list = tk.Label(card, text="", bg="#fffdf7", fg="#3d3222", font=("Segoe UI", 9), justify="left", anchor="w", wraplength=580)
        self.lbl_subjects_list.grid(row=6, column=1, columnspan=2, sticky="ew", pady=(2, 3))
        card.bind("<Configure>", self._on_lbg_card_configure)

        # Row 7: Output path
        tk.Label(card, text="4. Lưu file kết quả tại:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).grid(row=7, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(card, textvariable=self.var_output).grid(row=7, column=1, sticky="ew", pady=3)
        ttk.Button(card, text="Lưu thành...", command=self.browse_output).grid(row=7, column=2, sticky="ew", padx=(10, 0), pady=3)

        # Row 8: Checkboxes
        opts = tk.Frame(card, bg="#fffdf7")
        opts.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(6, 4))
        ttk.Checkbutton(opts, text="Chuẩn hóa tiêu đề theo Tuần mẫu", variable=self.var_norm_headers).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(opts, text="Kèm Phụ lục Phiếu học tập", variable=self.var_incl_appendix).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(opts, text="Chèn Đạo đức dù TKB ghi GVBM", variable=self.var_incl_daoduc).pack(side="left", padx=(0, 12))
        ttk.Checkbutton(opts, text="Tự sửa tên bài lệch trên bảng TKB", variable=self.var_fix_tkb).pack(side="left")

        # Row 9: Main action buttons (vivid rounded dashboard colors)
        actions = tk.Frame(card, bg="#fffdf7")
        actions.grid(row=9, column=0, columnspan=3, sticky="ew", pady=(8, 2))
        self.btn_run = ttk.Button(actions, text="⚡ TẠO GIÁO ÁN", style="Primary.TButton", command=self.start_generate)
        self.btn_run.pack(side="left")

        self.btn_open_file = ttk.Button(actions, text="📄 Mở file Word vừa tạo", style="Success.TButton", command=self.open_output_file, state="disabled")
        self.btn_open_file.pack(side="left", padx=(10, 0))

        self.btn_open_dir = ttk.Button(actions, text="📁 Mở thư mục chứa file", style="Slate.TButton", command=self.open_output_dir, state="disabled")
        self.btn_open_dir.pack(side="left", padx=(8, 0))

        # Status pill (rounded soft green pill strictly contained)
        status_frame = ttk.Frame(self.page_lbg, style="StatusPill.TFrame", padding=(14, 6))
        status_frame.pack(fill="x", pady=(0, 8))
        self.lbl_status = tk.Label(status_frame, textvariable=self.var_status, bg="#eef7ee", fg="#166534", font=("Segoe UI", 9, "bold"), anchor="w")
        self.lbl_status.pack(fill="x", padx=2)

        # Preview table card (rounded ivory card, proportional columns fit cleanly inside)
        tbl_card = ttk.Frame(self.page_lbg, style="SoftSection.TFrame", padding=(14, 12))
        tbl_card.pack(fill="both", expand=True)
        tk.Label(tbl_card, text="Bảng kiểm tra ghép từng tiết (Thứ Hai → Thứ Sáu):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", pady=(0, 6))

        tree_wrap = tk.Frame(tbl_card, bg="#fffdf7")
        tree_wrap.pack(fill="both", expand=True, padx=2, pady=(0, 2))
        cols = ("row", "day", "slot", "subject", "tkb", "status", "matched")
        self.tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", selectmode="browse", height=6)
        headers = [
            ("row", "Dòng", 44, False),
            ("day", "Thứ / Ngày", 112, False),
            ("slot", "Buổi - Tiết", 86, False),
            ("subject", "Môn (TKB)", 106, False),
            ("tkb", "Tên bài trên TKB", 205, True),
            ("status", "Trạng thái", 96, False),
            ("matched", "Bài học được ghép / Ghi chú", 255, True),
        ]
        for cid, cname, cw, st in headers:
            self.tree.heading(cid, text=cname)
            self.tree.column(cid, width=cw, minwidth=max(40, cw // 2), stretch=st, anchor="w")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tree.tag_configure("ok", background="#f0fdf4")
        self.tree.tag_configure("merge", background="#eff6ff")
        self.tree.tag_configure("warn", background="#fff7ed")
        self.tree.tag_configure("miss", background="#fef2f2")

        # --- TAB 1: Lịch Báo Giảng ---
        self._build_lichbg_tab(self.page_lichbg)

        # --- TAB 3: Làm Đề Thi ---
        self._build_dethi_tab(self.page_dethi)

        # --- TAB 4: Làm Thư Mời ---
        self._build_thumoi_tab(self.page_thumoi)

        # --- TAB 5: Thông Tin ---
        self._build_thongtin_tab(self.page_thongtin)

    def _build_lichbg_tab(self, parent):
        """Build the 'Lịch Báo Giảng' tab UI matching the warm-cream rounded card layout."""
        lc_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(16, 12))
        lc_card.pack(fill="x", pady=(0, 8))
        lc_card.columnconfigure(0, minsize=200)
        lc_card.columnconfigure(1, weight=1)
        lc_card.columnconfigure(2, minsize=185)

        # Row 0: Week + Scan + Font
        tk.Label(
            lc_card,
            text="Tuần cần tạo:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=3)
        w_row = tk.Frame(lc_card, bg="#fffdf7")
        w_row.grid(row=0, column=1, columnspan=2, sticky="ew", pady=3)

        sp_lich = ttk.Spinbox(
            w_row,
            from_=1,
            to=35,
            width=5,
            textvariable=self.var_lich_week,
            font=("Segoe UI", 10, "bold"),
            command=lambda: self.refresh_lichbg_week(auto_dates=True),
        )
        sp_lich.pack(side="left")
        sp_lich.bind("<Return>", lambda _e: self.refresh_lichbg_week(auto_dates=True))
        sp_lich.bind("<FocusOut>", lambda _e: self.refresh_lichbg_week(auto_dates=True))

        ttk.Button(
            w_row,
            text="🔍 Lấy bài theo Tuần",
            command=lambda: self.refresh_lichbg_week(auto_dates=True),
        ).pack(side="left", padx=(10, 0))
        ttk.Label(w_row, textvariable=self.var_lich_summary, foreground="#15803d", background="#fffdf7", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(12, 0)
        )

        ttk.Combobox(
            w_row,
            textvariable=self.var_lich_font,
            values=self.system_fonts,
            state="readonly",
            width=22,
            font=("Segoe UI", 9),
        ).pack(side="right")
        tk.Label(w_row, text="Font chữ:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="right", padx=(10, 6))

        # Row 1: Start date (Mon) + End date + Signer
        tk.Label(
            lc_card,
            text="Từ ngày (Thứ Hai):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=1, column=0, sticky="w", pady=3)
        dt_row = tk.Frame(lc_card, bg="#fffdf7")
        dt_row.grid(row=1, column=1, columnspan=2, sticky="ew", pady=3)

        days_vals = [f"{i:02d}" for i in range(1, 32)]
        months_vals = [f"{i:02d}" for i in range(1, 13)]
        years_vals = [str(y) for y in range(2025, 2031)]

        cb_ld = ttk.Combobox(dt_row, textvariable=self.var_lich_day, values=days_vals, width=4, font=("Segoe UI", 9))
        cb_ld.pack(side="left", padx=(0, 3))
        tk.Label(dt_row, text="/", bg="#fffdf7", fg="#6b5e4b", font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)
        cb_lm = ttk.Combobox(dt_row, textvariable=self.var_lich_month, values=months_vals, width=4, font=("Segoe UI", 9))
        cb_lm.pack(side="left", padx=2)
        tk.Label(dt_row, text="/", bg="#fffdf7", fg="#6b5e4b", font=("Segoe UI", 9, "bold")).pack(side="left", padx=2)
        cb_ly = ttk.Combobox(dt_row, textvariable=self.var_lich_year, values=years_vals, width=6, font=("Segoe UI", 9))
        cb_ly.pack(side="left", padx=(2, 10))
        tk.Label(
            dt_row,
            textvariable=self.var_lich_end_lbl,
            bg="#fffdf7",
            fg="#b45309",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")

        ttk.Entry(dt_row, textvariable=self.var_lich_signer, width=22, font=("Segoe UI", 9)).pack(side="right")
        tk.Label(dt_row, text="P.HT ký:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="right", padx=(10, 6))

        for w in (cb_ld, cb_lm, cb_ly):
            w.bind("<<ComboboxSelected>>", lambda _e: self.refresh_lichbg_week(auto_dates=False))
            w.bind("<FocusOut>", lambda _e: self.refresh_lichbg_week(auto_dates=False))

        # Row 2: Template (.docx)
        tk.Label(
            lc_card,
            text="1. Mẫu Lịch báo giảng (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=2, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(lc_card, textvariable=self.var_lich_tpl).grid(row=2, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(lc_card, text="Chọn file...", command=self.browse_lich_tpl).grid(
            row=2, column=2, sticky="ew", padx=(10, 0), pady=(3, 0)
        )
        tk.Label(
            lc_card,
            text="↳ Giữ nguyên khung bảng 35 tiết, tô xanh xen kẽ sáng/chiều, gộp ô thứ ngày và phần kí tên mẫu.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=3, column=1, columnspan=2, sticky="w", pady=(0, 3))

        # Row 4: KHDH / PPCT file (.docx)
        tk.Label(
            lc_card,
            text="2. Kế hoạch dạy học (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=4, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(lc_card, textvariable=self.var_lich_khdh).grid(row=4, column=1, sticky="ew", pady=3)
        ttk.Button(lc_card, text="Chọn file...", command=self.browse_lich_khdh).grid(
            row=4, column=2, sticky="ew", padx=(10, 0), pady=3
        )

        # Row 5: Output path
        tk.Label(
            lc_card,
            text="3. Lưu Lịch báo giảng tại:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=5, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(lc_card, textvariable=self.var_lich_output).grid(row=5, column=1, sticky="ew", pady=3)
        ttk.Button(lc_card, text="Lưu thành...", command=self.browse_lich_output).grid(
            row=5, column=2, sticky="ew", padx=(10, 0), pady=3
        )

        # Row 6: Checkboxes + Quick Edit hint
        opts_lich = tk.Frame(lc_card, bg="#fffdf7")
        opts_lich.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(4, 2))
        ttk.Checkbutton(
            opts_lich,
            text="Điền 'GVBM' cho các môn chuyên",
            variable=self.var_lich_gvbm,
            command=lambda: self.refresh_lichbg_week(auto_dates=False),
        ).pack(side="left", padx=(0, 14))
        ttk.Checkbutton(
            opts_lich,
            text="Lấy bài Đạo đức & Công nghệ từ KHDH",
            variable=self.var_lich_fill_dd_cn,
            command=lambda: self.refresh_lichbg_week(auto_dates=False),
        ).pack(side="left", padx=(0, 14))
        tk.Label(
            opts_lich,
            text="💡 Nhấp đúp dòng bên dưới để sửa nhanh tên bài / ghi chú",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 8, "italic"),
        ).pack(side="right")

        # Row 7: Main Action Buttons
        act_lich = tk.Frame(lc_card, bg="#fffdf7")
        act_lich.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(6, 2))
        self.btn_lich_run = ttk.Button(
            act_lich,
            text="⚡ TẠO LỊCH BÁO GIẢNG",
            style="Primary.TButton",
            command=self.start_generate_lichbg,
        )
        self.btn_lich_run.pack(side="left")
        self.btn_lich_open_file = ttk.Button(
            act_lich,
            text="📄 Mở file Word vừa tạo",
            style="Success.TButton",
            command=self.open_lich_output_file,
            state="disabled",
        )
        self.btn_lich_open_file.pack(side="left", padx=(10, 0))
        self.btn_lich_open_dir = ttk.Button(
            act_lich,
            text="📁 Mở thư mục chứa file",
            style="Slate.TButton",
            command=self.open_lich_output_dir,
            state="disabled",
        )
        self.btn_lich_open_dir.pack(side="left", padx=(8, 0))

        # Status Pill
        lich_status_frame = ttk.Frame(parent, style="StatusPill.TFrame", padding=(14, 6))
        lich_status_frame.pack(fill="x", pady=(0, 8))
        tk.Label(
            lich_status_frame,
            textvariable=self.var_lich_status,
            bg="#eef7ee",
            fg="#166534",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x", padx=2)

        # Preview Table Card
        lich_tbl_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(14, 10))
        lich_tbl_card.pack(fill="both", expand=True)
        tk.Label(
            lich_tbl_card,
            text="Bảng xem trước Lịch Báo Giảng (35 tiết từ Thứ Hai → Thứ Sáu):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 6))

        lc_wrap = tk.Frame(lich_tbl_card, bg="#fffdf7")
        lc_wrap.pack(fill="both", expand=True, padx=2, pady=(0, 2))

        lc_cols = ("row", "day", "slot", "subject", "lesson", "note", "src")
        self.lich_tree = ttk.Treeview(lc_wrap, columns=lc_cols, show="headings", selectmode="browse", height=7)
        lc_headers = [
            ("row", "Tiết", 40, False),
            ("day", "Thứ / Ngày", 96, False),
            ("slot", "Buổi - Tiết", 84, False),
            ("subject", "Môn học", 118, False),
            ("lesson", "Tên bài giảng", 385, True),
            ("note", "Ghi chú", 105, False),
            ("src", "Nguồn", 68, False),
        ]
        for cid, cname, cw, st in lc_headers:
            self.lich_tree.heading(cid, text=cname)
            self.lich_tree.column(cid, width=cw, minwidth=max(36, cw // 2), stretch=st, anchor="w")

        lc_vsb = ttk.Scrollbar(lc_wrap, orient="vertical", command=self.lich_tree.yview)
        self.lich_tree.configure(yscrollcommand=lc_vsb.set)
        self.lich_tree.pack(side="left", fill="both", expand=True)
        lc_vsb.pack(side="right", fill="y")

        self.lich_tree.tag_configure("morning", background="#fffdf7")
        self.lich_tree.tag_configure("afternoon", background="#eef8eb")
        self.lich_tree.tag_configure("edited", background="#eff6ff")
        self.lich_tree.bind("<Double-1>", self._edit_lichbg_row)

    def _build_thumoi_tab(self, parent):
        """Build the 'Làm Thư Mời' tab content matching the warm-cream rounded card layout."""
        tm_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(16, 12))
        tm_card.pack(fill="x", pady=(0, 8))
        tm_card.columnconfigure(0, minsize=210)
        tm_card.columnconfigure(1, weight=1)
        tm_card.columnconfigure(2, minsize=185)

        # Row 0: Word invitation template
        tk.Label(
            tm_card,
            text="1. Mẫu Thư mời (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(tm_card, textvariable=self.var_tm_template).grid(row=0, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(tm_card, text="Chọn file Word...", command=self.browse_tm_template).grid(
            row=0, column=2, sticky="ew", padx=(10, 0), pady=(3, 0)
        )
        tk.Label(
            tm_card,
            text="↳ Giữ nguyên khung viền xanh, hoa văn, phông chữ và bố cục thư mời (1 hoặc 2 phiếu/trang) của file mẫu này.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=1, column=1, columnspan=2, sticky="w", pady=(0, 4))

        # Row 2: Excel student list
        tk.Label(
            tm_card,
            text="2. Danh sách học sinh (.xlsx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=2, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(tm_card, textvariable=self.var_tm_excel).grid(row=2, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(tm_card, text="Chọn file Excel...", command=self.browse_tm_excel).grid(
            row=2, column=2, sticky="ew", padx=(10, 0), pady=(3, 0)
        )
        self.lbl_tm_excel_info = tk.Label(
            tm_card,
            text="↳ Tự động đọc cột Họ tên, Lớp, Ngày sinh... từ file Excel để điền lần lượt cho từng học sinh.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        )
        self.lbl_tm_excel_info.grid(row=3, column=1, columnspan=2, sticky="w", pady=(0, 4))

        # Row 4: Class, Issue Date (Ngày viết thư), Common Address
        days_opts = ["..."] + [str(d) for d in range(1, 32)]
        months_opts = ["..."] + [str(m) for m in range(1, 13)]
        years_opts = ["..."] + [str(y) for y in range(2024, 2032)]
        hours_opts = ["..."] + [str(h) for h in range(6, 22)]
        mins_opts = ["..."] + ["00", "15", "30", "45"]
        wd_opts = ["Theo mẫu", "Chủ nhật", "Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy"]

        tk.Label(
            tm_card,
            text="3. Lớp & Ngày viết thư:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=4, column=0, sticky="w", pady=3, padx=(0, 8))

        extra_row = tk.Frame(tm_card, bg="#fffdf7")
        extra_row.grid(row=4, column=1, columnspan=2, sticky="ew", pady=3)

        tk.Label(extra_row, text="Lớp:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Entry(extra_row, textvariable=self.var_tm_class, width=7).pack(side="left", padx=(4, 10))

        tk.Label(extra_row, text="Ngày", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(extra_row, textvariable=self.var_tm_issue_day, values=days_opts, width=4, font=("Segoe UI", 9)).pack(side="left", padx=(3, 6))
        tk.Label(extra_row, text="tháng", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(extra_row, textvariable=self.var_tm_issue_month, values=months_opts, width=4, font=("Segoe UI", 9)).pack(side="left", padx=(3, 6))
        tk.Label(extra_row, text="năm", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(extra_row, textvariable=self.var_tm_issue_year, values=years_opts, width=5, font=("Segoe UI", 9)).pack(side="left", padx=(3, 10))

        tk.Label(extra_row, text="Địa chỉ:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Entry(extra_row, textvariable=self.var_tm_address).pack(side="left", fill="x", expand=True, padx=(4, 0))

        # Row 5: Meeting time & date (Giờ họp & Ngày/Tháng/Năm họp)
        tk.Label(
            tm_card,
            text="4. Thời gian họp:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=5, column=0, sticky="w", pady=3, padx=(0, 8))

        meet_row = tk.Frame(tm_card, bg="#fffdf7")
        meet_row.grid(row=5, column=1, columnspan=2, sticky="ew", pady=3)

        cb_hr = ttk.Combobox(meet_row, textvariable=self.var_tm_hour, values=hours_opts, width=4, font=("Segoe UI", 9))
        cb_hr.pack(side="left", padx=(0, 3))
        tk.Label(meet_row, text="giờ", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        cb_mn = ttk.Combobox(meet_row, textvariable=self.var_tm_minute, values=mins_opts, width=4, font=("Segoe UI", 9))
        cb_mn.pack(side="left", padx=(0, 3))
        tk.Label(meet_row, text="phút, ngày", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))

        cb_md = ttk.Combobox(meet_row, textvariable=self.var_tm_meet_day, values=days_opts, width=4, font=("Segoe UI", 9))
        cb_md.pack(side="left", padx=(0, 4))
        tk.Label(meet_row, text="tháng", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        cb_mm = ttk.Combobox(meet_row, textvariable=self.var_tm_meet_month, values=months_opts, width=4, font=("Segoe UI", 9))
        cb_mm.pack(side="left", padx=(0, 4))
        tk.Label(meet_row, text="năm", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 4))
        cb_my = ttk.Combobox(meet_row, textvariable=self.var_tm_meet_year, values=years_opts, width=5, font=("Segoe UI", 9))
        cb_my.pack(side="left", padx=(0, 10))

        tk.Label(meet_row, text="Thứ:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(meet_row, textvariable=self.var_tm_meet_weekday, values=wd_opts, state="readonly", width=10, font=("Segoe UI", 9)).pack(side="left", padx=(4, 0))

        for w in (cb_md, cb_mm, cb_my):
            w.bind("<<ComboboxSelected>>", lambda _e: self._auto_update_meet_weekday())
            w.bind("<FocusOut>", lambda _e: self._auto_update_meet_weekday())

        # Row 6: Output path
        tk.Label(
            tm_card,
            text="5. Lưu file Thư mời tại:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=6, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(tm_card, textvariable=self.var_tm_output).grid(row=6, column=1, sticky="ew", pady=3)
        ttk.Button(tm_card, text="Lưu thành...", command=self.browse_tm_output).grid(
            row=6, column=2, sticky="ew", padx=(10, 0), pady=3
        )

        # Row 7: Options + School year + Font picker
        sy_opts = ["...", "2024-2025", "2025-2026", "2026-2027", "2027-2028", "2028-2029", "2029-2030"]
        opts_tm = tk.Frame(tm_card, bg="#fffdf7")
        opts_tm.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(4, 2))
        ttk.Checkbutton(
            opts_tm,
            text="In đậm tên học sinh",
            variable=self.var_tm_bold_name,
        ).pack(side="left", padx=(0, 14))
        tk.Label(opts_tm, text="Năm học:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(0, 6))
        ttk.Combobox(
            opts_tm,
            textvariable=self.var_tm_school_year,
            values=sy_opts,
            width=11,
            font=("Segoe UI", 9),
        ).pack(side="left")
        ttk.Combobox(
            opts_tm,
            textvariable=self.var_tm_font,
            values=self.system_fonts,
            state="readonly",
            width=22,
            font=("Segoe UI", 9),
        ).pack(side="right")
        tk.Label(opts_tm, text="Font tên học sinh:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="right", padx=(10, 6))

        # Row 8: Main action buttons
        actions_tm = tk.Frame(tm_card, bg="#fffdf7")
        actions_tm.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(6, 2))
        self.btn_tm_run = ttk.Button(
            actions_tm,
            text="⚡ TẠO THƯ MỜI WORD",
            style="Primary.TButton",
            command=self.start_generate_thumoi,
        )
        self.btn_tm_run.pack(side="left")

        self.btn_tm_open_file = ttk.Button(
            actions_tm,
            text="📄 Mở file Thư mời vừa tạo",
            style="Success.TButton",
            command=self.open_tm_output_file,
            state="disabled",
        )
        self.btn_tm_open_file.pack(side="left", padx=(10, 0))

        self.btn_tm_open_dir = ttk.Button(
            actions_tm,
            text="📁 Mở thư mục chứa file",
            style="Slate.TButton",
            command=self.open_tm_output_dir,
            state="disabled",
        )
        self.btn_tm_open_dir.pack(side="left", padx=(8, 0))

        # Status pill
        tm_status_frame = ttk.Frame(parent, style="StatusPill.TFrame", padding=(14, 6))
        tm_status_frame.pack(fill="x", pady=(0, 8))
        tk.Label(
            tm_status_frame,
            textvariable=self.var_tm_status,
            bg="#eef7ee",
            fg="#166534",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x", padx=2)

        # Preview Treeview of students
        tm_tbl_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(14, 12))
        tm_tbl_card.pack(fill="both", expand=True)
        tk.Label(
            tm_tbl_card,
            text="Danh sách học sinh sẽ xuất Thư mời:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 6))

        tm_tree_wrap = tk.Frame(tm_tbl_card, bg="#fffdf7")
        tm_tree_wrap.pack(fill="both", expand=True, padx=2, pady=(0, 2))
        tm_cols = ("stt", "name", "dob", "gender", "cls", "status")
        self.tm_tree = ttk.Treeview(tm_tree_wrap, columns=tm_cols, show="headings", selectmode="browse", height=6)
        tm_headers = [
            ("stt", "STT", 50, False),
            ("name", "Họ và tên học sinh", 260, True),
            ("dob", "Ngày sinh", 110, False),
            ("gender", "Giới tính", 90, False),
            ("cls", "Lớp", 90, False),
            ("status", "Trạng thái", 220, True),
        ]
        for cid, cname, cw, st in tm_headers:
            self.tm_tree.heading(cid, text=cname)
            self.tm_tree.column(cid, width=cw, minwidth=max(40, cw // 2), stretch=st, anchor="w")

        tm_vsb = ttk.Scrollbar(tm_tree_wrap, orient="vertical", command=self.tm_tree.yview)
        self.tm_tree.configure(yscrollcommand=tm_vsb.set)
        self.tm_tree.pack(side="left", fill="both", expand=True)
        tm_vsb.pack(side="right", fill="y")
        self.tm_tree.tag_configure("ok", background="#f0fdf4")
        self.tm_tree.tag_configure("ready", background="#fffdf7")

    def scan_week(self):
        try:
            week = int(self.var_week.get())
        except Exception:
            week = 2
            self.var_week.set(2)

        self.manual_subject_files = []
        lbg_candidate = os.path.join(self.docs_dir, f"TUAN {week} - 2026-2027.docx")
        if os.path.exists(lbg_candidate):
            self.var_lbg.set(lbg_candidate)
        elif not self.var_lbg.get():
            self.var_lbg.set(lbg_candidate)

        out_candidate = os.path.join(self.docs_dir, f"TUAN {week} - 2026-2027 (Hoan Chinh).docx")
        self.var_output.set(out_candidate)

        files = find_subject_files_for_week(self.var_subjects_dir.get().strip(), week)
        self._update_subject_label(files)

    def _update_subject_label(self, files: List[str]):
        if not files:
            self.lbl_subjects_list.config(text="⚠ Chưa tìm thấy file môn học nào cho tuần này (hãy chọn thư mục hoặc chọn nhiều file).", fg="#b91c1c")
            self.lbl_scan_summary.config(text="Chưa có file môn học", fg="#b91c1c")
        else:
            names = " | ".join(os.path.basename(f) for f in files)
            self.lbl_subjects_list.config(text=names, fg="#166534")
            self.lbl_scan_summary.config(text=f"Tìm thấy {len(files)} file môn học", fg="#15803d")

    def browse_template(self):
        p = filedialog.askopenfilename(title="Chọn file Word Tuần 1 mẫu", filetypes=[("Word Document", "*.docx")])
        if p:
            self.var_template.set(p)

    def browse_lbg(self):
        p = filedialog.askopenfilename(title="Chọn file Word Lịch báo giảng Tuần", filetypes=[("Word Document", "*.docx")])
        if p:
            self.var_lbg.set(p)

    def browse_subjects_dir(self):
        d = filedialog.askdirectory(title="Chọn thư mục chứa giáo án các môn")
        if d:
            self.var_subjects_dir.set(d)
            self.manual_subject_files = []
            files = find_subject_files_for_week(d, int(self.var_week.get() or 2))
            self._update_subject_label(files)

    def browse_subject_files(self):
        ps = filedialog.askopenfilenames(title="Chọn tất cả file Word môn học trong tuần", filetypes=[("Word Document", "*.docx")])
        if ps:
            self.manual_subject_files = list(ps)
            self.var_subjects_dir.set(f"(Đã chọn thủ công {len(ps)} file)")
            self._update_subject_label(self.manual_subject_files)

    def browse_output(self):
        p = filedialog.asksaveasfilename(
            title="Lưu file giáo án tuần hoàn chỉnh",
            defaultextension=".docx",
            initialfile=os.path.basename(self.var_output.get() or "TUAN_HOAN_CHINH.docx"),
            filetypes=[("Word Document", "*.docx")],
        )
        if p:
            self.var_output.set(p)

    def start_generate(self):
        tpl = self.var_template.get().strip()
        lbg = self.var_lbg.get().strip()
        out_path = self.var_output.get().strip()
        week = int(self.var_week.get() or 2)

        if self.manual_subject_files:
            subj_files = self.manual_subject_files
        else:
            subj_files = find_subject_files_for_week(self.var_subjects_dir.get().strip(), week)

        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("Thiếu file", f"Không tìm thấy file Tuần 1 mẫu:\n{tpl}")
            return
        if not lbg or not os.path.exists(lbg):
            messagebox.showerror("Thiếu file", f"Không tìm thấy file Lịch báo giảng:\n{lbg}")
            return
        if not subj_files:
            messagebox.showerror("Thiếu file", "Chưa có file Word môn học nào để ghép.")
            return
        if not out_path:
            messagebox.showerror("Thiếu đường dẫn", "Vui lòng chọn nơi lưu file Word đầu ra.")
            return

        self.btn_run.config(state="disabled")
        self.btn_open_file.config(state="disabled")
        self.btn_open_dir.config(state="disabled")
        self.var_status.set("⏳ Đang đọc Lịch báo giảng và ghép giáo án Word (giữ nguyên bảng & hình ảnh)...")

        sel_font = self.var_lbg_font.get().strip()
        font_opt = "" if (not sel_font or sel_font == FONT_KEEP_TEMPLATE) else sel_font

        def worker():
            try:
                res = build_weekly_docx(
                    template_week1_path=tpl,
                    lbg_week_path=lbg,
                    subject_files=subj_files,
                    output_path=out_path,
                    include_dao_duc_even_if_gvbm=self.var_incl_daoduc.get(),
                    normalize_headers=self.var_norm_headers.get(),
                    include_appendix=self.var_incl_appendix.get(),
                    fix_timetable_mismatches=self.var_fix_tkb.get(),
                    font_name=font_opt,
                )
                self.after(0, lambda: self._on_success(res))
            except Exception as exc:
                self.after(0, lambda: self._on_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_success(self, res: dict):
        self.btn_run.config(state="normal")
        self.last_output_path = res["output_path"]
        self.btn_open_file.config(state="normal")
        self.btn_open_dir.config(state="normal")

        self.var_status.set(
            f"✅ Hoàn tất! Đã chèn {res['inserted_lessons']} bài | Gộp 2 tiết: {res['merged_slots']} | "
            f"GVBM/ISMART/BDĐP: {res['placeholders']} | Thiếu: {res['missing']}  →  {self.last_output_path}"
        )

        for item in self.tree.get_children():
            self.tree.delete(item)

        for m in res["matches"]:
            action = m["action"]
            if action == "insert_lesson":
                st_text = "Đã chèn bài"
                tag = "warn" if m["warning"] else "ok"
            elif action == "merged_prev":
                st_text = "Gộp tiết trước"
                tag = "merge"
            elif action == "missing":
                st_text = "Thiếu file"
                tag = "miss"
            else:
                st_text = "GVBM / Chờ"
                tag = ""

            matched_col = m["matched_title"]
            if m["warning"]:
                matched_col = f"{matched_col}  [⚠ {m['warning']}]".strip()

            self.tree.insert(
                "",
                "end",
                values=(
                    m["row"],
                    m["day"],
                    f"{m['session']} - T{m['period']}",
                    m["subject"],
                    m["tkb_lesson"],
                    st_text,
                    matched_col,
                ),
                tags=(tag,) if tag else (),
            )

        messagebox.showinfo(
            "Thành công!",
            f"Đã ghép xong file giáo án tuần:\n{self.last_output_path}\n\n"
            f"• Đã chèn: {res['inserted_lessons']} bài\n"
            f"• Gộp 2 tiết: {res['merged_slots']} tiết\n"
            f"• GVBM/ISMART/BDĐP: {res['placeholders']} tiết\n"
            f"• Thiếu: {res['missing']} tiết",
        )

    def _on_error(self, err_msg: str):
        self.btn_run.config(state="normal")
        self.var_status.set(f"❌ Lỗi: {err_msg}")
        messagebox.showerror("Lỗi ghép giáo án", err_msg)

    def open_output_file(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            os.startfile(self.last_output_path)

    def open_output_dir(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(self.last_output_path)])

    # --- Tab 2 (Làm Thư Mời) handlers ---
    def browse_tm_template(self):
        p = filedialog.askopenfilename(title="Chọn file Word mẫu Thư mời", filetypes=[("Word Document", "*.docx")])
        if p:
            self.var_tm_template.set(p)

    def browse_tm_excel(self):
        p = filedialog.askopenfilename(
            title="Chọn file Excel danh sách học sinh",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if not p:
            return
        self.var_tm_excel.set(p)
        self._load_tm_excel_preview(p)

    def _load_tm_excel_preview(self, excel_path: str):
        try:
            parsed = parse_student_list_excel(excel_path)
            students = parsed["students"]
            cls_name = parsed["class_name"]
            if cls_name:
                self.var_tm_class.set(cls_name)
            sy_raw = parsed.get("school_year", "")
            if sy_raw:
                self.var_tm_school_year.set(re.sub(r"\s*[-–]\s*", "-", sy_raw).strip())

            # Suggest clean output path alongside Excel file
            base_dir = os.path.dirname(os.path.abspath(excel_path)) or self.docs_dir
            cls_tag = re.sub(r"[^\w.\-]+", "_", cls_name) if cls_name else "HS"
            self.var_tm_output.set(os.path.join(base_dir, f"Thu_Moi_Lop_{cls_tag}.docx"))

            for item in self.tm_tree.get_children():
                self.tm_tree.delete(item)
            for stu in students:
                self.tm_tree.insert(
                    "",
                    "end",
                    values=(
                        stu["stt"],
                        stu["name"],
                        stu["dob"],
                        stu["gender"],
                        stu["class_name"] or cls_name,
                        "Sẵn sàng điền",
                    ),
                    tags=("ready",),
                )

            cls_info = f" • Lớp {cls_name}" if cls_name else ""
            self.lbl_tm_excel_info.config(
                text=f"↳ Đã nhận diện {len(students)} học sinh{cls_info} (Sheet: {parsed['sheet_name']}).",
                fg="#15803d",
            )
            self.var_tm_status.set(f"✅ Đã đọc {len(students)} học sinh{cls_info}. Bấm 'TẠO THƯ MỜI WORD' để xuất file.")
        except Exception as exc:
            self.lbl_tm_excel_info.config(text=f"⚠ Lỗi đọc Excel: {exc}", fg="#b91c1c")
            self.var_tm_status.set(f"❌ Lỗi đọc file Excel: {exc}")
            messagebox.showerror("Lỗi đọc file Excel", str(exc))

    def browse_tm_output(self):
        p = filedialog.asksaveasfilename(
            title="Lưu file Word Thư mời hoàn chỉnh",
            defaultextension=".docx",
            initialfile=os.path.basename(self.var_tm_output.get() or "Thu_Moi_Hoan_Chinh.docx"),
            filetypes=[("Word Document", "*.docx")],
        )
        if p:
            self.var_tm_output.set(p)

    def _auto_update_meet_weekday(self):
        """Auto-fill Vietnamese day-of-week when meeting day/month/year form a valid date."""
        try:
            d = int(self.var_tm_meet_day.get().strip())
            m = int(self.var_tm_meet_month.get().strip())
            y = int(self.var_tm_meet_year.get().strip())
            dt = datetime.date(y, m, d)
            names = ["Thứ Hai", "Thứ Ba", "Thứ Tư", "Thứ Năm", "Thứ Sáu", "Thứ Bảy", "Chủ nhật"]
            self.var_tm_meet_weekday.set(names[dt.weekday()])
        except Exception:
            pass

    def start_generate_thumoi(self):
        tpl = self.var_tm_template.get().strip()
        xlsx = self.var_tm_excel.get().strip()
        out_path = self.var_tm_output.get().strip()

        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("Thiếu file", f"Không tìm thấy file Word mẫu Thư mời:\n{tpl}")
            return
        if not xlsx or not os.path.exists(xlsx):
            messagebox.showerror("Thiếu file", f"Không tìm thấy file Excel danh sách học sinh:\n{xlsx}")
            return
        if not out_path:
            messagebox.showerror("Thiếu đường dẫn", "Vui lòng chọn nơi lưu file Word Thư mời.")
            return

        self.btn_tm_run.config(state="disabled")
        self.btn_tm_open_file.config(state="disabled")
        self.btn_tm_open_dir.config(state="disabled")
        self.var_tm_status.set("⏳ Đang đọc danh sách học sinh và tạo Thư mời hàng loạt (giữ nguyên khung viền mẫu)...")

        cls_val = self.var_tm_class.get().strip()
        hh = self.var_tm_hour.get().strip()
        mm = self.var_tm_minute.get().strip()
        md = self.var_tm_meet_day.get().strip()
        mmo = self.var_tm_meet_month.get().strip()
        my = self.var_tm_meet_year.get().strip()
        mwd = self.var_tm_meet_weekday.get().strip()
        id_ = self.var_tm_issue_day.get().strip()
        imo = self.var_tm_issue_month.get().strip()
        iy = self.var_tm_issue_year.get().strip()
        sy = self.var_tm_school_year.get().strip()
        addr = self.var_tm_address.get().strip()
        bold_n = self.var_tm_bold_name.get()
        sel_tm_font = self.var_tm_font.get().strip()
        tm_font_opt = "" if (not sel_tm_font or sel_tm_font == FONT_KEEP_TEMPLATE) else sel_tm_font

        def worker():
            try:
                res = build_invitations_docx(
                    template_path=tpl,
                    excel_path=xlsx,
                    output_path=out_path,
                    class_override=cls_val,
                    meeting_hour=hh,
                    meeting_minute=mm,
                    meeting_day=md,
                    meeting_month=mmo,
                    meeting_year=my,
                    meeting_weekday=mwd,
                    issue_day=id_,
                    issue_month=imo,
                    issue_year=iy,
                    school_year=sy,
                    address_override=addr,
                    bold_name=bold_n,
                    font_name=tm_font_opt,
                )
                self.after(0, lambda: self._on_tm_success(res))
            except Exception as exc:
                self.after(0, lambda e=str(exc): self._on_tm_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_tm_success(self, res: dict):
        self.btn_tm_run.config(state="normal")
        self.last_tm_output_path = res["output_path"]
        self.btn_tm_open_file.config(state="normal")
        self.btn_tm_open_dir.config(state="normal")

        cls_disp = res["class_name"] or ""
        self.var_tm_status.set(
            f"✅ Hoàn tất! Đã tạo {res['total_students']} thư mời ({res['total_pages']} trang, {res['cards_per_page']} phiếu/trang)  →  {self.last_tm_output_path}"
        )

        for item in self.tm_tree.get_children():
            self.tm_tree.delete(item)
        for stu in res["students"]:
            self.tm_tree.insert(
                "",
                "end",
                values=(
                    stu["stt"],
                    stu["name"],
                    stu["dob"],
                    stu["gender"],
                    stu["class_name"] or cls_disp,
                    "Đã xuất Thư mời",
                ),
                tags=("ok",),
            )

        messagebox.showinfo(
            "Thành công!",
            f"Đã xuất xong file Thư mời Word:\n{self.last_tm_output_path}\n\n"
            f"• Tổng số học sinh: {res['total_students']} em\n"
            f"• Lớp: {cls_disp}\n"
            f"• Số trang Word: {res['total_pages']} trang ({res['cards_per_page']} thư mời/trang)",
        )

    def _on_tm_error(self, err_msg: str):
        self.btn_tm_run.config(state="normal")
        self.var_tm_status.set(f"❌ Lỗi: {err_msg}")
        messagebox.showerror("Lỗi tạo Thư mời", err_msg)

    def open_tm_output_file(self):
        if self.last_tm_output_path and os.path.exists(self.last_tm_output_path):
            os.startfile(self.last_tm_output_path)

    def open_tm_output_dir(self):
        if self.last_tm_output_path and os.path.exists(self.last_tm_output_path):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(self.last_tm_output_path)])

    # --- TAB 2: Lịch Báo Giảng handlers ---
    def _get_lich_monday_date(self) -> datetime.date:
        try:
            d = int(self.var_lich_day.get().strip())
            m = int(self.var_lich_month.get().strip())
            y = int(self.var_lich_year.get().strip())
            return datetime.date(y, m, d)
        except Exception:
            mon, _ = suggest_week_dates(self._safe_lich_week())
            return mon

    def _safe_lich_week(self) -> int:
        try:
            return max(1, min(52, int(self.var_lich_week.get())))
        except Exception:
            self.var_lich_week.set(18)
            return 18

    def browse_lich_tpl(self):
        p = filedialog.askopenfilename(title="Chọn file Word mẫu Lịch báo giảng", filetypes=[("Word Document", "*.docx")])
        if p:
            self.var_lich_tpl.set(p)
            try:
                _, signer = parse_lbg_template_slots(p)
                if signer:
                    self.var_lich_signer.set(signer)
            except Exception:
                pass
            self.refresh_lichbg_week(auto_dates=False)

    def browse_lich_khdh(self):
        p = filedialog.askopenfilename(title="Chọn file Kế hoạch dạy học / Phân phối chương trình (.docx)", filetypes=[("Word Document", "*.docx")])
        if p:
            self.var_lich_khdh.set(p)
            self.refresh_lichbg_week(auto_dates=False)

    def browse_lich_output(self):
        p = filedialog.asksaveasfilename(
            title="Lưu file Lịch báo giảng Word",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
            initialfile=os.path.basename(self.var_lich_output.get() or f"TUAN {self._safe_lich_week()} - 2026-2027.docx"),
        )
        if p:
            self.var_lich_output.set(p)

    def _on_lbg_card_configure(self, event):
        new_w = max(320, event.width - 235)
        if abs(new_w - self._last_subj_wrap) >= 12:
            self._last_subj_wrap = new_w
            self.lbl_subjects_list.config(wraplength=new_w)

    def refresh_lichbg_week(self, auto_dates: bool = True):
        week = self._safe_lich_week()
        if auto_dates:
            mon, fri = suggest_week_dates(week)
            self.var_lich_day.set(f"{mon.day:02d}")
            self.var_lich_month.set(f"{mon.month:02d}")
            self.var_lich_year.set(str(mon.year))
            self.var_lich_output.set(os.path.join(self.docs_dir, f"TUAN {week} - 2026-2027.docx"))
        else:
            mon = self._get_lich_monday_date()
            fri = mon + datetime.timedelta(days=4)

        self.var_lich_end_lbl.set(f"→ Thứ Sáu: {fri:%d/%m/%Y}")

        tpl = self.var_lich_tpl.get().strip()
        if not tpl or not os.path.exists(tpl):
            self.var_lich_summary.set("Chưa có file mẫu LBG")
            return

        khdh = self.var_lich_khdh.get().strip()
        subj_dir = self.var_subjects_dir.get().strip()
        mark_gvbm = self.var_lich_gvbm.get()
        fill_dd_cn = self.var_lich_fill_dd_cn.get()

        self._lich_req_id += 1
        req_id = self._lich_req_id

        # Fast path (<2 ms): already cached in memory -> update synchronously with zero flicker
        if is_lbg_data_cached(tpl, khdh):
            try:
                rows, stats = build_lbg_preview_rows(
                    template_path=tpl,
                    week=week,
                    monday_date=mon,
                    khdh_path=khdh,
                    subjects_dir=subj_dir,
                    mark_specialists_gvbm=mark_gvbm,
                    fill_daoduc_congnghe=fill_dd_cn,
                )
                self._apply_lich_preview_result(req_id, week, mon, fri, rows, stats)
            except Exception as exc:
                self.var_lich_status.set(f"❌ Lỗi đọc dữ liệu Tuần {week}: {exc}")
            return

        # Cold load (initial startup or newly selected KHDH/template): run off UI thread
        self.var_lich_summary.set("Đang nạp KHDH...")
        self.var_lich_status.set(f"⏳ Đang nạp dữ liệu Tuần {week:02d}...")

        def worker():
            try:
                rows, stats = build_lbg_preview_rows(
                    template_path=tpl,
                    week=week,
                    monday_date=mon,
                    khdh_path=khdh,
                    subjects_dir=subj_dir,
                    mark_specialists_gvbm=mark_gvbm,
                    fill_daoduc_congnghe=fill_dd_cn,
                )
                self.after(0, lambda: self._apply_lich_preview_result(req_id, week, mon, fri, rows, stats))
            except Exception as exc:
                self.after(0, lambda e=str(exc): self._on_lich_preview_error(req_id, week, e))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_lich_preview_result(self, req_id: int, week: int, mon: datetime.date, fri: datetime.date, rows, stats):
        if req_id != self._lich_req_id:
            return
        self.lich_preview_rows = rows
        self._render_lich_tree()
        self.var_lich_summary.set(f"Đã nạp {stats['filled']} tiết bài học • {stats['gvbm']} GVBM")
        self.var_lich_status.set(
            f"Sẵn sàng xuất Lịch báo giảng Tuần {week:02d} ({mon:%d/%m/%Y} – {fri:%d/%m/%Y}). Bấm '⚡ TẠO LỊCH BÁO GIẢNG' để tạo file Word."
        )

    def _on_lich_preview_error(self, req_id: int, week: int, err: str):
        if req_id != self._lich_req_id:
            return
        self.var_lich_summary.set("Lỗi nạp dữ liệu")
        self.var_lich_status.set(f"❌ Lỗi đọc dữ liệu Tuần {week}: {err}")

    def _render_lich_tree(self):
        existing = self.lich_tree.get_children()
        rows = self.lich_preview_rows
        if len(existing) == len(rows):
            for idx, r in enumerate(rows):
                tag = "edited" if r.source_tag == "Đã sửa" else ("afternoon" if "chiều" in r.session.lower() else "morning")
                vals = (
                    idx + 1,
                    r.day_label.replace("\n", " - "),
                    f"{r.session} T{r.period}",
                    r.subject,
                    r.lesson.replace("\n", " | "),
                    r.note,
                    r.source_tag,
                )
                self.lich_tree.item(str(idx), values=vals, tags=(tag,))
            return

        for item in existing:
            self.lich_tree.delete(item)
        for idx, r in enumerate(rows):
            tag = "edited" if r.source_tag == "Đã sửa" else ("afternoon" if "chiều" in r.session.lower() else "morning")
            self.lich_tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    idx + 1,
                    r.day_label.replace("\n", " - "),
                    f"{r.session} T{r.period}",
                    r.subject,
                    r.lesson.replace("\n", " | "),
                    r.note,
                    r.source_tag,
                ),
                tags=(tag,),
            )

    def _edit_lichbg_row(self, _event=None):
        sel = self.lich_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx < 0 or idx >= len(self.lich_preview_rows):
            return
        row_obj = self.lich_preview_rows[idx]

        dlg = tk.Toplevel(self)
        dlg.title(f"Chỉnh sửa Tiết {idx + 1} ({row_obj.day_label.replace(chr(10), ' ')} - {row_obj.session} T{row_obj.period})")
        dlg.geometry("560x310")
        dlg.resizable(False, False)
        dlg.configure(bg="#fffdf7")
        dlg.transient(self)
        dlg.grab_set()

        wrap = tk.Frame(dlg, bg="#fffdf7", padx=16, pady=14)
        wrap.pack(fill="both", expand=True)

        tk.Label(wrap, text="Môn học:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        v_subj = tk.StringVar(value=row_obj.subject)
        ttk.Entry(wrap, textvariable=v_subj).pack(fill="x", pady=(2, 8))

        tk.Label(wrap, text="Tên bài giảng:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        txt_lesson = tk.Text(wrap, height=5, font=("Segoe UI", 9), wrap="word", relief="solid", bd=1)
        txt_lesson.pack(fill="x", pady=(2, 8))
        txt_lesson.insert("1.0", row_obj.lesson)

        tk.Label(wrap, text="Ghi chú:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        v_note = tk.StringVar(value=row_obj.note)
        ttk.Entry(wrap, textvariable=v_note).pack(fill="x", pady=(2, 12))

        btns = tk.Frame(wrap, bg="#fffdf7")
        btns.pack(fill="x")

        def save_edit():
            row_obj.subject = v_subj.get().strip()
            row_obj.lesson = txt_lesson.get("1.0", "end").rstrip("\n")
            row_obj.note = v_note.get().strip()
            row_obj.source_tag = "Đã sửa"
            self._render_lich_tree()
            dlg.destroy()

        ttk.Button(btns, text="Lưu thay đổi", style="Primary.TButton", command=save_edit).pack(side="left")
        ttk.Button(btns, text="Hủy", style="Slate.TButton", command=dlg.destroy).pack(side="right")

    def start_generate_lichbg(self):
        tpl = self.var_lich_tpl.get().strip()
        out_path = self.var_lich_output.get().strip()
        if not tpl or not os.path.exists(tpl):
            messagebox.showerror("Thiếu file mẫu", "Vui lòng chọn 1. Mẫu Lịch báo giảng (.docx) hợp lệ.")
            return
        if not out_path:
            messagebox.showerror("Thiếu đường dẫn lưu", "Vui lòng chọn nơi lưu file Lịch báo giảng đầu ra.")
            return
        if not self.lich_preview_rows:
            self.refresh_lichbg_week(auto_dates=False)
        if not self.lich_preview_rows:
            messagebox.showerror("Chưa có dữ liệu", "Không đọc được danh sách tiết học từ file mẫu.")
            return

        week = self._safe_lich_week()
        mon = self._get_lich_monday_date()
        signer = self.var_lich_signer.get().strip() or "Nguyễn Ngọc Vinh"
        font_sel = self.var_lich_font.get().strip()
        rows_copy = list(self.lich_preview_rows)

        self.btn_lich_run.config(state="disabled")
        self.var_lich_status.set(f"⏳ Đang tạo Lịch báo giảng Tuần {week:02d}...")

        def worker():
            try:
                saved = generate_lbg_docx(
                    template_path=tpl,
                    output_path=out_path,
                    week=week,
                    monday_date=mon,
                    rows=rows_copy,
                    signer_name=signer,
                    font_name=font_sel,
                )
                self.after(0, lambda p=saved, w=week: self._on_lich_success(p, w))
            except Exception as exc:
                self.after(0, lambda e=str(exc): self._on_lich_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_lich_success(self, saved_path: str, week: int):
        self.btn_lich_run.config(state="normal")
        self.last_lich_output_path = saved_path
        self.btn_lich_open_file.config(state="normal")
        self.btn_lich_open_dir.config(state="normal")
        self.var_lich_status.set(f"✅ Đã xuất thành công Lịch báo giảng Tuần {week:02d}  →  {saved_path}")

        # Convenience: also sync Tab 1 week/LBG path if user wants to merge lesson plans right after!
        self.var_week.set(week)
        self.var_lbg.set(saved_path)
        self.scan_week()
        self.var_lbg.set(saved_path)

        messagebox.showinfo(
            "Thành công!",
            f"Đã tạo xong file Lịch báo giảng Word:\n{saved_path}\n\n"
            "Mẹo: Hệ thống đã tự điền sẵn đường dẫn Lịch báo giảng này qua Tab 'Giáo Án Tuần' nếu bạn muốn ghép giáo án ngay!",
        )

    def _on_lich_error(self, err_msg: str):
        self.btn_lich_run.config(state="normal")
        self.var_lich_status.set(f"❌ Lỗi: {err_msg}")
        messagebox.showerror("Lỗi tạo Lịch báo giảng", err_msg)

    def open_lich_output_file(self):
        if self.last_lich_output_path and os.path.exists(self.last_lich_output_path):
            os.startfile(self.last_lich_output_path)

    def open_lich_output_dir(self):
        if self.last_lich_output_path and os.path.exists(self.last_lich_output_path):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(self.last_lich_output_path)])

    def _build_dethi_tab(self, parent):
        """Build Tab 3 ('Làm Đề Thi') UI for shuffling or cloning exam templates."""
        dt_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(16, 12))
        dt_card.pack(fill="x", pady=(0, 8))
        dt_card.columnconfigure(0, minsize=200)
        dt_card.columnconfigure(1, weight=1)
        dt_card.columnconfigure(2, minsize=185)

        # Row 0: Mode + Number of sets + Font
        tk.Label(
            dt_card,
            text="Chế độ tạo đề:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=3)
        mode_row = tk.Frame(dt_card, bg="#fffdf7")
        mode_row.grid(row=0, column=1, columnspan=2, sticky="ew", pady=3)

        ttk.Radiobutton(
            mode_row,
            text="🔀 Xáo trộn đề thi",
            variable=self.var_dt_mode,
            value="shuffle",
            command=self._on_dt_mode_change,
        ).pack(side="left", padx=(0, 14))

        ttk.Radiobutton(
            mode_row,
            text="📄 Giữ nguyên mẫu có sẵn",
            variable=self.var_dt_mode,
            value="keep",
            command=self._on_dt_mode_change,
        ).pack(side="left", padx=(0, 18))

        tk.Label(
            mode_row,
            text="Số bộ đề cần làm:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left", padx=(4, 6))
        ttk.Spinbox(
            mode_row,
            from_=1,
            to=100,
            width=5,
            textvariable=self.var_dt_num_sets,
            font=("Segoe UI", 10, "bold"),
        ).pack(side="left")

        ttk.Combobox(
            mode_row,
            textvariable=self.var_dt_font,
            values=self.system_fonts,
            state="readonly",
            width=22,
            font=("Segoe UI", 9),
        ).pack(side="right")
        tk.Label(mode_row, text="Font chữ:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(
            side="right", padx=(10, 6)
        )

        # Row 1: Sample exam template (.docx)
        tk.Label(
            dt_card,
            text="1. Mẫu Đề thi có sẵn (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=1, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(dt_card, textvariable=self.var_dt_template).grid(row=1, column=1, sticky="ew", pady=(3, 0))
        ttk.Button(dt_card, text="Chọn file...", command=self.browse_dt_template).grid(
            row=1, column=2, sticky="ew", padx=(10, 0), pady=(3, 0)
        )
        tk.Label(
            dt_card,
            text="↳ Tự động nhận diện Câu 1, Câu 2, Bài 1... và đáp án A, B, C, D. Giữ nguyên công thức, hình ảnh & bảng biểu.",
            bg="#fffdf7",
            fg="#1d6fe8",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=2, column=1, columnspan=2, sticky="w", pady=(0, 3))

        # Row 3: MC Question bank (.docx - optional, supports multiple files)
        tk.Label(
            dt_card,
            text="2. -Thư viện Trắc nghiệm (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=3, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(dt_card, textvariable=self.var_dt_mc_bank, state="readonly").grid(
            row=3, column=1, sticky="ew", pady=3
        )
        mc_btn_wrap = tk.Frame(dt_card, bg="#fffdf7")
        mc_btn_wrap.grid(row=3, column=2, sticky="ew", padx=(10, 0), pady=3)
        mc_btn_wrap.columnconfigure(0, weight=1)
        ttk.Button(mc_btn_wrap, text="Chọn nhiều file...", command=self.browse_dt_mc_bank).grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(mc_btn_wrap, text="✕", width=3, command=self.clear_dt_mc_bank).grid(
            row=0, column=1, padx=(4, 0)
        )

        # Row 4: Essay Question bank (.docx - optional, supports multiple files)
        tk.Label(
            dt_card,
            text="    -Thư viện Tự luận (.docx):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=4, column=0, sticky="w", pady=(3, 0), padx=(0, 8))
        ttk.Entry(dt_card, textvariable=self.var_dt_essay_bank, state="readonly").grid(
            row=4, column=1, sticky="ew", pady=(3, 0)
        )
        es_btn_wrap = tk.Frame(dt_card, bg="#fffdf7")
        es_btn_wrap.grid(row=4, column=2, sticky="ew", padx=(10, 0), pady=(3, 0))
        es_btn_wrap.columnconfigure(0, weight=1)
        ttk.Button(es_btn_wrap, text="Chọn nhiều file...", command=self.browse_dt_essay_bank).grid(
            row=0, column=0, sticky="ew"
        )
        ttk.Button(es_btn_wrap, text="✕", width=3, command=self.clear_dt_essay_bank).grid(
            row=0, column=1, padx=(4, 0)
        )
        tk.Label(
            dt_card,
            text="↳ Tùy chọn: chọn 1 hoặc nhiều file Word riêng cho Trắc nghiệm & Tự luận (để trống cả 2 sẽ lấy câu hỏi trực tiếp từ Mẫu Đề thi).",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 8, "italic"),
            anchor="w",
        ).grid(row=5, column=1, columnspan=2, sticky="w", pady=(0, 3))

        # Row 6: Single Output .docx file
        tk.Label(
            dt_card,
            text="3. Lưu file Đề thi hoàn chỉnh tại:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=6, column=0, sticky="w", pady=3, padx=(0, 8))
        ttk.Entry(dt_card, textvariable=self.var_dt_output_file).grid(row=6, column=1, sticky="ew", pady=3)
        ttk.Button(dt_card, text="Lưu thành...", command=self.browse_dt_output_file).grid(
            row=6, column=2, sticky="ew", padx=(10, 0), pady=3
        )

        # Row 7: Exam code & question count options
        tk.Label(
            dt_card,
            text="4. Mã đề & Số câu mỗi đề:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
        ).grid(row=7, column=0, sticky="w", pady=3, padx=(0, 8))
        name_row = tk.Frame(dt_card, bg="#fffdf7")
        name_row.grid(row=7, column=1, columnspan=2, sticky="ew", pady=3)

        tk.Label(name_row, text="Mã đề bắt đầu:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(0, 4)
        )
        ttk.Spinbox(
            name_row,
            from_=1,
            to=9999,
            width=6,
            textvariable=self.var_dt_start_code,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")
        tk.Label(name_row, text="Số câu TN (0=theo mẫu):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(14, 4)
        )
        ttk.Spinbox(
            name_row,
            from_=0,
            to=500,
            width=4,
            textvariable=self.var_dt_mc_count,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")
        tk.Label(name_row, text="TL (0=theo mẫu):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(
            side="left", padx=(8, 4)
        )
        ttk.Spinbox(
            name_row,
            from_=0,
            to=500,
            width=4,
            textvariable=self.var_dt_essay_count,
            font=("Segoe UI", 9, "bold"),
        ).pack(side="left")
        ttk.Label(
            name_row,
            textvariable=self.var_dt_summary,
            foreground="#15803d",
            background="#fffdf7",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="right")

        # Row 8: Shuffle & code checkboxes
        opts_dt = tk.Frame(dt_card, bg="#fffdf7")
        opts_dt.grid(row=8, column=0, columnspan=3, sticky="ew", pady=(4, 2))
        self.chk_dt_shuffle_q = ttk.Checkbutton(
            opts_dt,
            text="Xáo trộn thứ tự câu hỏi (theo từng phần)",
            variable=self.var_dt_shuffle_q,
        )
        self.chk_dt_shuffle_q.pack(side="left", padx=(0, 14))
        self.chk_dt_shuffle_opt = ttk.Checkbutton(
            opts_dt,
            text="Xáo trộn đáp án A, B, C, D",
            variable=self.var_dt_shuffle_opt,
        )
        self.chk_dt_shuffle_opt.pack(side="left", padx=(0, 14))
        ttk.Checkbutton(
            opts_dt,
            text="Tự động cập nhật 'Mã đề / Đề số' trong file",
            variable=self.var_dt_update_code,
        ).pack(side="left")

        # Row 9: Action Buttons
        act_dt = tk.Frame(dt_card, bg="#fffdf7")
        act_dt.grid(row=9, column=0, columnspan=3, sticky="ew", pady=(6, 2))
        self.btn_dt_run = ttk.Button(
            act_dt,
            text="⚡ TẠO FILE ĐỀ THI",
            style="Primary.TButton",
            command=self.start_generate_dethi,
        )
        self.btn_dt_run.pack(side="left")
        ttk.Button(
            act_dt,
            text="🔍 Quét lại mẫu đề",
            command=self.scan_dt_template,
        ).pack(side="left", padx=(8, 0))
        self.btn_dt_open_first = ttk.Button(
            act_dt,
            text="📄 Mở file Word vừa tạo",
            style="Success.TButton",
            command=self.open_dt_first_file,
            state="disabled",
        )
        self.btn_dt_open_first.pack(side="left", padx=(10, 0))
        self.btn_dt_open_dir = ttk.Button(
            act_dt,
            text="📁 Mở thư mục chứa file",
            style="Slate.TButton",
            command=self.open_dt_output_dir,
            state="disabled",
        )
        self.btn_dt_open_dir.pack(side="left", padx=(8, 0))

        # Status Pill
        dt_status_frame = ttk.Frame(parent, style="StatusPill.TFrame", padding=(14, 6))
        dt_status_frame.pack(fill="x", pady=(0, 8))
        tk.Label(
            dt_status_frame,
            textvariable=self.var_dt_status,
            bg="#eef7ee",
            fg="#166534",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x", padx=2)

        # Preview Table Card
        dt_tbl_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(14, 10))
        dt_tbl_card.pack(fill="both", expand=True)

        hdr_row = tk.Frame(dt_tbl_card, bg="#fffdf7")
        hdr_row.pack(fill="x", pady=(0, 6))
        self.lbl_dt_table_title = tk.Label(
            hdr_row,
            text="Xem trước cấu trúc câu hỏi trong đề mẫu (hoặc danh sách bộ đề sau khi tạo):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 10, "bold"),
            anchor="w",
        )
        self.lbl_dt_table_title.pack(side="left")

        dt_wrap = tk.Frame(dt_tbl_card, bg="#fffdf7")
        dt_wrap.pack(fill="both", expand=True, padx=2, pady=(0, 2))

        dt_cols = ("col1", "col2", "col3", "col4", "col5")
        self.dt_tree = ttk.Treeview(dt_wrap, columns=dt_cols, show="headings", selectmode="browse", height=8)
        dt_vsb = ttk.Scrollbar(dt_wrap, orient="vertical", command=self.dt_tree.yview)
        self.dt_tree.configure(yscrollcommand=dt_vsb.set)
        self.dt_tree.pack(side="left", fill="both", expand=True)
        dt_vsb.pack(side="right", fill="y")

        self.dt_tree.tag_configure("mc", background="#fffdf7")
        self.dt_tree.tag_configure("essay", background="#eef8eb")
        self.dt_tree.tag_configure("done", background="#eff6ff")
        self.dt_tree.bind("<Double-1>", self._on_dt_tree_double_click)
        self._configure_dt_tree_columns("questions")
        self._on_dt_mode_change()

    # --- TAB 3: Làm Đề Thi handlers ---
    def _configure_dt_tree_columns(self, view_kind: str):
        if view_kind == "generated":
            headers = [
                ("col1", "STT", 48, False),
                ("col2", "Mã đề", 90, False),
                ("col3", "Tên file Word", 260, True),
                ("col4", "Chế độ", 140, False),
                ("col5", "Trạng thái (Nhấp đúp để mở)", 220, True),
            ]
        else:
            headers = [
                ("col1", "STT", 48, False),
                ("col2", "Phần", 150, False),
                ("col3", "Nhãn câu", 90, False),
                ("col4", "Loại câu hỏi", 155, False),
                ("col5", "Nội dung tóm tắt", 360, True),
            ]
        for cid, cname, cw, st in headers:
            self.dt_tree.heading(cid, text=cname)
            self.dt_tree.column(cid, width=cw, minwidth=max(40, cw // 2), stretch=st, anchor="w")

    def _on_dt_mode_change(self):
        is_shuffle = self.var_dt_mode.get() == "shuffle"
        state = "normal" if is_shuffle else "disabled"
        self.chk_dt_shuffle_q.config(state=state)
        self.chk_dt_shuffle_opt.config(state=state)
        if not is_shuffle and self.var_dt_start_code.get() == 101:
            self.var_dt_start_code.set(1)
        elif is_shuffle and self.var_dt_start_code.get() == 1:
            self.var_dt_start_code.set(101)

    def browse_dt_template(self):
        path = filedialog.askopenfilename(
            title="Chọn file Mẫu Đề thi (.docx)",
            initialdir=self.docs_dir,
            filetypes=[("Word Documents", "*.docx")],
        )
        if path:
            self.var_dt_template.set(path)
            base_name = os.path.splitext(os.path.basename(path))[0]
            out_dir = os.path.dirname(path) or self.docs_dir
            self.var_dt_output_file.set(os.path.join(out_dir, f"{base_name}_Bo_De.docx"))
            self.scan_dt_template(sync_counts_from_template=True)

    def _format_bank_display(self, paths: List[str]) -> str:
        if not paths:
            return ""
        if len(paths) == 1:
            return paths[0]
        names = ", ".join(os.path.basename(p) for p in paths)
        return f"({len(paths)} file) {names}"

    def browse_dt_mc_bank(self):
        paths = filedialog.askopenfilenames(
            title="Chọn một hoặc nhiều file Thư viện Trắc nghiệm (.docx)",
            initialdir=self.docs_dir,
            filetypes=[("Word Documents", "*.docx")],
        )
        if paths:
            self.dt_mc_bank_files = list(paths)
            self.var_dt_mc_bank.set(self._format_bank_display(self.dt_mc_bank_files))
            if self.var_dt_template.get().strip():
                self.scan_dt_template()

    def clear_dt_mc_bank(self):
        self.dt_mc_bank_files = []
        self.var_dt_mc_bank.set("")
        if self.var_dt_template.get().strip():
            self.scan_dt_template()

    def browse_dt_essay_bank(self):
        paths = filedialog.askopenfilenames(
            title="Chọn một hoặc nhiều file Thư viện Tự luận (.docx)",
            initialdir=self.docs_dir,
            filetypes=[("Word Documents", "*.docx")],
        )
        if paths:
            self.dt_essay_bank_files = list(paths)
            self.var_dt_essay_bank.set(self._format_bank_display(self.dt_essay_bank_files))
            if self.var_dt_template.get().strip():
                self.scan_dt_template()

    def clear_dt_essay_bank(self):
        self.dt_essay_bank_files = []
        self.var_dt_essay_bank.set("")
        if self.var_dt_template.get().strip():
            self.scan_dt_template()

    def browse_dt_output_file(self):
        cur = self.var_dt_output_file.get().strip()
        init_dir = os.path.dirname(cur) if cur else self.docs_dir
        init_name = os.path.basename(cur) if cur else "Bo_De_Thi_Hoan_Chinh.docx"
        path = filedialog.asksaveasfilename(
            title="Lưu file Đề thi hoàn chỉnh (.docx)",
            initialdir=init_dir,
            initialfile=init_name,
            defaultextension=".docx",
            filetypes=[("Word Documents", "*.docx")],
        )
        if path:
            self.var_dt_output_file.set(path)

    def scan_dt_template(self, sync_counts_from_template: bool = False):
        tpl = self.var_dt_template.get().strip()
        mc_list = list(self.dt_mc_bank_files)
        es_list = list(self.dt_essay_bank_files)
        if not tpl or not os.path.exists(tpl):
            self.var_dt_summary.set("Chưa chọn mẫu đề thi")
            self.var_dt_status.set("⚠️ Vui lòng chọn file Mẫu Đề thi (.docx) hợp lệ.")
            return
        missing_qb = [p for p in (mc_list + es_list) if not os.path.exists(p)]
        if missing_qb:
            self.var_dt_summary.set("Không thấy thư viện")
            self.var_dt_status.set(f"⚠️ Không tìm thấy file thư viện: {os.path.basename(missing_qb[0])}")
            return
        try:
            info = inspect_exam_template(
                tpl,
                mc_bank_paths=mc_list,
                essay_bank_paths=es_list,
            )
        except Exception as exc:
            self.var_dt_summary.set("Lỗi đọc file")
            self.var_dt_status.set(f"❌ Không đọc được dữ liệu: {exc}")
            return

        if sync_counts_from_template and info["template_question_count"] > 0:
            self.var_dt_mc_count.set(info["template_mc_count"])
            self.var_dt_essay_count.set(info["template_essay_count"])

        self._dt_generated_files = []
        self._configure_dt_tree_columns("questions")
        if info["source_type"] == "bank":
            src_label = f"Thư viện ({info['bank_file_count']} file)"
        else:
            src_label = "đề mẫu"
        self.lbl_dt_table_title.config(text=f"Xem trước danh sách câu hỏi từ {src_label}:")
        for item in self.dt_tree.get_children():
            self.dt_tree.delete(item)

        for q in info["questions_preview"]:
            tag = "mc" if q["option_count"] > 0 else "essay"
            self.dt_tree.insert(
                "",
                "end",
                values=(q["index"], q["section"], q["label"], q["type"], q["snippet"]),
                tags=(tag,),
            )

        total_q = info["total_questions"]
        mc_q = info["mc_questions"]
        es_q = info["essay_questions"]
        self.var_dt_summary.set(f"Nguồn ({src_label}): {total_q} câu ({mc_q} TN, {es_q} TL)")
        if total_q == 0:
            self.var_dt_status.set(
                f"⚠️ Chưa nhận diện được câu hỏi (Câu 1, Bài 1...) trong {src_label}. Bạn vẫn có thể dùng chế độ 'Giữ nguyên mẫu có sẵn'."
            )
        else:
            self.var_dt_status.set(
                f"✅ Đã quét xong {src_label}: {total_q} câu hỏi ({mc_q} trắc nghiệm, {es_q} tự luận). Sẵn sàng tạo bộ đề!"
            )

    def start_generate_dethi(self):
        tpl = self.var_dt_template.get().strip()
        mc_list = list(self.dt_mc_bank_files)
        es_list = list(self.dt_essay_bank_files)
        out_file = self.var_dt_output_file.get().strip()
        mode = self.var_dt_mode.get()

        if not tpl or not os.path.exists(tpl):
            messagebox.showwarning("Thiếu file mẫu", "Vui lòng chọn file Mẫu Đề thi (.docx)!")
            return
        missing_qb = [p for p in (mc_list + es_list) if not os.path.exists(p)]
        if missing_qb:
            messagebox.showwarning(
                "Thiếu thư viện câu hỏi",
                f"File Thư viện câu hỏi không tồn tại:\n{missing_qb[0]}",
            )
            return
        if not out_file:
            messagebox.showwarning("Thiếu đường dẫn lưu", "Vui lòng chọn đường dẫn lưu file Đề thi (.docx)!")
            return
        if not out_file.lower().endswith(".docx"):
            out_file += ".docx"
            self.var_dt_output_file.set(out_file)
        try:
            num_sets = int(self.var_dt_num_sets.get())
            if num_sets < 1 or num_sets > 100:
                raise ValueError
        except Exception:
            messagebox.showwarning("Số bộ đề không hợp lệ", "Vui lòng nhập số bộ đề từ 1 đến 100.")
            return
        try:
            start_code = int(self.var_dt_start_code.get())
        except Exception:
            start_code = 101 if mode == "shuffle" else 1
        try:
            mc_cnt = max(0, int(self.var_dt_mc_count.get()))
        except Exception:
            mc_cnt = 0
        try:
            es_cnt = max(0, int(self.var_dt_essay_count.get()))
        except Exception:
            es_cnt = 0

        shuffle_q = self.var_dt_shuffle_q.get()
        shuffle_opt = self.var_dt_shuffle_opt.get()
        update_code = self.var_dt_update_code.get()
        font_opt = self.var_dt_font.get()

        self.btn_dt_run.config(state="disabled")
        self.var_dt_status.set(f"⏳ Đang gộp {num_sets} bộ đề vào 1 file Word... Vui lòng chờ.")

        def worker():
            try:
                res = generate_exams(
                    template_path=tpl,
                    output_path=out_file,
                    num_sets=num_sets,
                    mode=mode,
                    shuffle_questions=shuffle_q,
                    shuffle_options=shuffle_opt,
                    update_exam_code=update_code,
                    start_code=start_code,
                    font_name=font_opt,
                    mc_bank_paths=mc_list,
                    essay_bank_paths=es_list,
                    mc_count=mc_cnt,
                    essay_count=es_cnt,
                )
                self.after(0, lambda r=res: self._on_dt_success(r))
            except Exception as exc:
                self.after(0, lambda e=str(exc): self._on_dt_error(e))

        threading.Thread(target=worker, daemon=True).start()

    def _on_dt_success(self, res: dict):
        self.btn_dt_run.config(state="normal")
        self.last_dt_output_dir = res["output_dir"]
        self._dt_generated_files = res["generated_files"]
        self.last_dt_first_file = res.get("output_path") or (
            self._dt_generated_files[0]["file_path"] if self._dt_generated_files else ""
        )

        self.btn_dt_open_first.config(state="normal" if self.last_dt_first_file else "disabled")
        self.btn_dt_open_dir.config(state="normal" if self.last_dt_first_file else "disabled")

        self._configure_dt_tree_columns("generated")
        self.lbl_dt_table_title.config(
            text="Danh sách các Mã đề đã gộp chung trong 1 file Word (nhấp đúp dòng bất kỳ để mở):"
        )
        for item in self.dt_tree.get_children():
            self.dt_tree.delete(item)
        for f_info in self._dt_generated_files:
            self.dt_tree.insert(
                "",
                "end",
                iid=str(f_info["set_index"]),
                values=(
                    f_info["set_index"],
                    f_info["code"],
                    f_info["filename"],
                    f_info["mode_label"],
                    f"Đã gộp ({f_info['question_count']} câu)",
                ),
                tags=("done",),
            )

        mode_vn = "Xáo trộn đề thi" if res["mode"] == "shuffle" else "Giữ nguyên mẫu có sẵn"
        codes_str = ", ".join(f["code"] for f in self._dt_generated_files)
        self.var_dt_status.set(
            f"✅ Hoàn tất! Đã xuất chung {res['num_sets']} mã đề ({codes_str}) vào 1 file Word  →  {self.last_dt_first_file}"
        )
        messagebox.showinfo(
            "Thành công!",
            f"Đã xuất chung {res['num_sets']} bộ đề ({mode_vn}) vào 1 file Word:\n{self.last_dt_first_file}\n\n"
            f"• Các mã đề: {codes_str}\n"
            f"• Số câu mỗi đề: {res['total_questions']} câu",
        )

    def _on_dt_error(self, err_msg: str):
        self.btn_dt_run.config(state="normal")
        self.var_dt_status.set(f"❌ Lỗi: {err_msg}")
        messagebox.showerror("Lỗi tạo đề thi", err_msg)

    def _on_dt_tree_double_click(self, _event=None):
        sel = self.dt_tree.selection()
        if not sel or not self._dt_generated_files:
            return
        try:
            idx = int(sel[0]) - 1
            if 0 <= idx < len(self._dt_generated_files):
                fpath = self._dt_generated_files[idx]["file_path"]
                if os.path.exists(fpath):
                    os.startfile(fpath)
        except Exception:
            pass

    def open_dt_first_file(self):
        if self.last_dt_first_file and os.path.exists(self.last_dt_first_file):
            os.startfile(self.last_dt_first_file)

    def open_dt_output_dir(self):
        if self.last_dt_first_file and os.path.exists(self.last_dt_first_file):
            subprocess.Popen(["explorer", "/select,", os.path.normpath(self.last_dt_first_file)])
        elif self.last_dt_output_dir and os.path.exists(self.last_dt_output_dir):
            os.startfile(self.last_dt_output_dir)

    def _build_thongtin_tab(self, parent):
        """Build Tab 5 ('Thông Tin') with balanced 2-column Author/Copyright & BIDV VietQR cards."""
        outer = ttk.Frame(parent, style="SoftSection.TFrame", padding=(24, 16))
        outer.pack(fill="both", expand=True)

        center_wrap = tk.Frame(outer, bg="#fffdf7")
        center_wrap.pack(expand=True, fill="x", padx=24, pady=8)
        center_wrap.columnconfigure(0, weight=1, uniform="tt_col")
        center_wrap.columnconfigure(1, minsize=24)
        center_wrap.columnconfigure(2, weight=1, uniform="tt_col")
        center_wrap.rowconfigure(0, weight=1)

        # Left Card: Author & Copyright Notice (rounded TintCard.TFrame)
        notice_card = ttk.Frame(center_wrap, style="TintCard.TFrame", padding=(24, 20))
        notice_card.grid(row=0, column=0, sticky="nsew")

        tk.Label(
            notice_card,
            text="📜 THÔNG TIN TÁC GIẢ & BẢN QUYỀN",
            bg="#f5eede",
            fg="#78350f",
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))

        tk.Frame(notice_card, bg="#d8cbb0", height=1).pack(fill="x", pady=(0, 14))

        author_hdr = tk.Frame(notice_card, bg="#f5eede")
        author_hdr.pack(anchor="w", pady=(0, 10))
        tk.Label(
            author_hdr,
            text="Người viết ứng dụng:",
            bg="#f5eede",
            fg="#6b5e4b",
            font=("Segoe UI", 10),
        ).pack(side="left")
        tk.Label(
            author_hdr,
            text="Nguyễn Thanh",
            bg="#f5eede",
            fg="#b45309",
            font=("Segoe UI", 13, "bold"),
        ).pack(side="left", padx=(6, 0))

        tk.Label(
            notice_card,
            text="Auto Quản Lý Lớp Học • Quét mã QR Zalo bên phải để kết nối & hỗ trợ sử dụng.",
            bg="#f5eede",
            fg="#3d3222",
            font=("Segoe UI", 10),
            justify="left",
            wraplength=430,
            anchor="w",
        ).pack(fill="x", pady=(0, 10))

        tk.Label(
            notice_card,
            text="© 2026 Nguyễn Thanh. Bản quyền thuộc về tác giả.",
            bg="#f5eede",
            fg="#6b5e4b",
            font=("Segoe UI", 9, "italic"),
            justify="left",
            wraplength=430,
            anchor="w",
        ).pack(fill="x", pady=(0, 14))

        # Rounded warning pill inside notice_card
        warn_canvas = tk.Canvas(notice_card, bg="#f5eede", highlightthickness=0, bd=0, height=62)
        warn_canvas.pack(fill="x", side="bottom", pady=(6, 0))
        warn_lbl = tk.Label(
            warn_canvas,
            text="⚠️ Lưu ý bản quyền: 1 key chỉ sử dụng được cho 1 máy theo mã máy và tuyệt đối không share mã key cho người khác.",
            bg="#fef2f2",
            fg="#b91c1c",
            font=("Segoe UI", 9, "bold"),
            justify="left",
            wraplength=400,
            anchor="w",
        )
        warn_win = warn_canvas.create_window(12, 10, window=warn_lbl, anchor="nw")

        def _draw_warn_pill(_e=None):
            w = warn_canvas.winfo_width()
            if w < 40:
                return
            warn_lbl.configure(wraplength=max(200, w - 28))
            warn_canvas.update_idletasks()
            h = max(48, warn_lbl.winfo_reqheight() + 20)
            warn_canvas.configure(height=h)
            warn_canvas.itemconfigure(warn_win, width=max(180, w - 24))
            warn_canvas.delete("pill")
            r = 12
            x1, y1, x2, y2 = 1, 1, w - 2, h - 2
            pts = [
                x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r,
                x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2,
                x1, y2, x1, y2 - r, x1, y1 + r, x1, y1,
            ]
            warn_canvas.create_polygon(pts, smooth=True, fill="#fef2f2", outline="#fecaca", width=1, tags="pill")
            warn_canvas.tag_lower("pill")

        warn_canvas.bind("<Configure>", _draw_warn_pill)

        # Center subtle divider
        tk.Frame(center_wrap, bg="#e2d7c1", width=1).grid(row=0, column=1, sticky="ns", pady=8)

        # Right Card: BIDV & VietQR (rounded BankCard.TFrame)
        bank_card = ttk.Frame(center_wrap, style="BankCard.TFrame", padding=(24, 16))
        bank_card.grid(row=0, column=2, sticky="nsew")
        bank_inner = tk.Frame(bank_card, bg="#fffdf7")
        bank_inner.pack(expand=True, anchor="center")
        imgs = []
        bank_card._imgs = imgs  # Keep PhotoImage references alive

        logos_path = os.path.join(BUNDLE_DIR, "assets", "bank_logos.png")
        if os.path.exists(logos_path):
            logos_img = tk.PhotoImage(file=logos_path)
            imgs.append(logos_img)
            tk.Label(bank_inner, image=logos_img, bg="#fffdf7", bd=0).pack(pady=(0, 8))

        qr_path = os.path.join(BUNDLE_DIR, "assets", "bank_qr.png")
        if os.path.exists(qr_path):
            qr_img = tk.PhotoImage(file=qr_path)
            qr_compact = qr_img.zoom(3, 3).subsample(4, 4)
            imgs.extend([qr_img, qr_compact])
            self._bank_qr_img_full = qr_img
            self._bank_qr_img_compact = qr_compact
            self._bank_qr_lbl = tk.Label(bank_inner, image=qr_img, bg="#fffdf7", bd=0)
            self._bank_qr_lbl.pack(pady=(0, 8))

        tk.Label(
            bank_inner,
            text="NGUYỄN MINH THANH",
            bg="#fffdf7",
            fg="#111827",
            font=("Segoe UI", 13, "bold"),
        ).pack(pady=(0, 4))

        acct_row = tk.Frame(bank_inner, bg="#fffdf7")
        acct_row.pack(pady=(0, 4))
        tk.Label(
            acct_row,
            text="6015999939",
            bg="#fffdf7",
            fg="#1f2937",
            font=("Segoe UI", 13, "bold"),
        ).pack(side="left", padx=(0, 8))

        def _copy_stk():
            self.clipboard_clear()
            self.clipboard_append("6015999939")
            self.update_idletasks()
            btn_copy_stk.config(text="✅ Đã copy")
            self.after(1800, lambda: btn_copy_stk.config(text="📋 Copy STK") if btn_copy_stk.winfo_exists() else None)

        btn_copy_stk = ttk.Button(acct_row, text="📋 Copy STK", command=_copy_stk)
        btn_copy_stk.pack(side="left")

        tk.Label(
            bank_inner,
            text="BIDV-CN KHANH HOA PGD VINH HAI",
            bg="#fffdf7",
            fg="#6b7280",
            font=("Segoe UI", 10, "bold"),
        ).pack()

    def _build_author_footer(self, parent, pack_side="bottom", pady=(8, 0), wrap_in_card=True):
        """Render the Author & Zalo QR footer card consistently in main sheet and activation dialog."""
        if wrap_in_card:
            footer_card = ttk.Frame(parent, style="SoftSection.TFrame", padding=(14, 8))
        else:
            footer_card = tk.Frame(parent, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=14, pady=10)
        footer_card.pack(side=pack_side, fill="x", pady=pady)
        imgs = []
        footer_card._imgs = imgs  # Keep PhotoImage references alive with the card widget

        accent_path = os.path.join(BUNDLE_DIR, "assets", "ui", "accent_pill.png")
        if os.path.exists(accent_path):
            acc_img = tk.PhotoImage(file=accent_path)
            imgs.append(acc_img)
            tk.Label(footer_card, image=acc_img, bg="#fffdf7", bd=0).pack(side="left", fill="y", padx=(0, 12), pady=4)
        else:
            tk.Frame(footer_card, bg="#b45309", width=4).pack(side="left", fill="y", padx=(0, 12))

        # Pack right-side Zalo QR & divider BEFORE left_info so QR image is never pushed off-screen
        qr_path = os.path.join(BUNDLE_DIR, "assets", "zalo_qr.png")
        if os.path.exists(qr_path):
            qr_card = ttk.Frame(footer_card, style="TintCard.TFrame", padding=(8, 8))
            qr_card.pack(side="right")
            qr_img = tk.PhotoImage(file=qr_path).subsample(2, 2)
            imgs.append(qr_img)
            tk.Label(qr_card, image=qr_img, bg="#f5eede").pack()
            tk.Label(
                qr_card,
                text="Zalo: Nguyễn Thanh",
                bg="#f5eede",
                fg="#78350f",
                font=("Segoe UI", 8, "bold"),
            ).pack(pady=(3, 0))
            tk.Frame(footer_card, bg="#e2d7c1", width=1).pack(side="right", fill="y", padx=12, pady=4)

        left_info = tk.Frame(footer_card, bg="#fffdf7")
        left_info.pack(side="left", fill="both", expand=True)

        author_row = tk.Frame(left_info, bg="#fffdf7")
        author_row.pack(anchor="w", pady=(0, 1))
        tk.Label(
            author_row,
            text="Người viết ứng dụng:",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 10),
        ).pack(side="left")
        tk.Label(
            author_row,
            text="Nguyễn Thanh",
            bg="#fffdf7",
            fg="#b45309",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left", padx=(6, 0))

        tk.Label(
            left_info,
            text="Auto Quản Lý Lớp Học  •  Quét mã QR Zalo bên phải để kết nối & hỗ trợ sử dụng.",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(anchor="w", pady=(1, 0))

        def _add_link_item(row_frame, icon_name: str, label_txt: str, link_txt: str, target_url: str):
            icon_path = os.path.join(BUNDLE_DIR, "assets", "ui", icon_name)
            cb = lambda _e=None, u=target_url: webbrowser.open(u)
            if os.path.exists(icon_path):
                ico_img = tk.PhotoImage(file=icon_path)
                imgs.append(ico_img)
                lbl_ico = tk.Label(row_frame, image=ico_img, bg="#fffdf7", bd=0, cursor="hand2")
                lbl_ico.pack(side="left", padx=(0, 6))
                lbl_ico.bind("<Button-1>", cb)
            tk.Label(row_frame, text=label_txt, bg="#fffdf7", fg="#6b5e4b", font=("Segoe UI", 9)).pack(side="left")
            lbl_lnk = tk.Label(
                row_frame,
                text=link_txt,
                bg="#fffdf7",
                fg="#1d6fe8",
                font=("Segoe UI", 9, "underline"),
                cursor="hand2",
            )
            lbl_lnk.pack(side="left", padx=(5, 0))
            lbl_lnk.bind("<Button-1>", cb)

        contact_row = tk.Frame(left_info, bg="#fffdf7")
        contact_row.pack(anchor="w", pady=(3, 0))
        _add_link_item(contact_row, "gmail_icon.png", "Gmail:", "kim.shin.101991@gmail.com", "mailto:kim.shin.101991@gmail.com")
        tk.Label(contact_row, text="•", bg="#fffdf7", fg="#cbbba0", font=("Segoe UI", 10)).pack(side="left", padx=(12, 12))
        _add_link_item(contact_row, "facebook_icon.png", "Facebook:", "https://www.facebook.com/DeJay.Arthur", "https://www.facebook.com/DeJay.Arthur")

        discord_row = tk.Frame(left_info, bg="#fffdf7")
        discord_row.pack(anchor="w", pady=(3, 1))
        _add_link_item(discord_row, "discord_icon.png", "Discord:", "https://discord.com/users/1015906042795802674", "https://discord.com/users/1015906042795802674")
        tk.Label(discord_row, text="•", bg="#fffdf7", fg="#cbbba0", font=("Segoe UI", 10)).pack(side="left", padx=(10, 10))
        _add_link_item(discord_row, "instagram_icon.png", "Instagram:", "https://www.instagram.com/harrykim1991/", "https://www.instagram.com/harrykim1991/")

        hours_row = tk.Frame(left_info, bg="#fffdf7")
        hours_row.pack(anchor="w", pady=(3, 0))
        clock_icon_path = os.path.join(BUNDLE_DIR, "assets", "ui", "clock_icon.png")
        if os.path.exists(clock_icon_path):
            clk_img = tk.PhotoImage(file=clock_icon_path)
            imgs.append(clk_img)
            tk.Label(hours_row, image=clk_img, bg="#fffdf7", bd=0).pack(side="left", padx=(0, 6))
        tk.Label(hours_row, text="Giờ làm việc :", bg="#fffdf7", fg="#6b5e4b", font=("Segoe UI", 9)).pack(side="left")
        tk.Label(hours_row, text="14h00 - 22h00", bg="#fffdf7", fg="#b45309", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(5, 0))

    def _attach_responsive_scaling(self, win: tk.Toplevel, base_w: int, base_h: int, min_w: int, min_h: int):
        """Center a Toplevel dialog at its fixed size and lock resizing."""
        sw = max(800, win.winfo_screenwidth())
        sh = max(600, win.winfo_screenheight())
        init_w = min(base_w, max(min_w, sw - 40))
        init_h = min(base_h, max(min_h, sh - 60))
        pos_x = max(0, (sw - init_w) // 2)
        pos_y = max(0, (sh - init_h) // 2 - 15)
        win.geometry(f"{init_w}x{init_h}+{pos_x}+{pos_y}")
        win.resizable(False, False)

    def _prompt_activation_dialog(self, init_msg: str = "", exit_on_cancel: bool = False):
        """Show clean warm-cream Activation / License Info modal bound to this PC's HWID."""
        hwid = get_machine_hwid()
        result_box = {"info": self.license_info if not exit_on_cancel else None}

        dlg = tk.Toplevel(self)
        dlg.title("Kích hoạt Bản quyền - Quản Lý Lớp Học")
        dlg.configure(bg="#efe6d2")
        if getattr(self, "_app_icon_img", None):
            try:
                dlg.iconphoto(False, self._app_icon_img)
            except Exception:
                pass
        if not exit_on_cancel:
            dlg.transient(self)
        dlg.grab_set()

        card = tk.Frame(dlg, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=20, pady=16)
        card.pack(fill="both", expand=True, padx=14, pady=14)

        tk.Label(
            card,
            text="🔐 KÍCH HOẠT BẢN QUYỀN SỬ DỤNG",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 13, "bold"),
            anchor="w",
        ).pack(fill="x")

        if self.license_info is not None and not exit_on_cancel:
            sub_txt = f"Trạng thái hiện tại: Đã kích hoạt ({self.license_info.expiry_label}) • Mã seri #{self.license_info.serial_id}"
            sub_fg = "#15803d"
        else:
            sub_txt = init_msg or "Vui lòng gửi Mã máy bên dưới cho tác giả Nguyễn Thanh để nhận Key kích hoạt."
            sub_fg = "#b45309"
        tk.Label(card, text=sub_txt, bg="#fffdf7", fg=sub_fg, font=("Segoe UI", 9, "bold"), justify="left", wraplength=840, anchor="w").pack(fill="x", pady=(4, 10))

        # HWID box
        hw_box = tk.Frame(card, bg="#f5eede", highlightbackground="#d8cbb0", highlightthickness=1, padx=12, pady=10)
        hw_box.pack(fill="x", pady=(0, 10))
        tk.Label(hw_box, text="Mã máy của bạn (HWID):", bg="#f5eede", fg="#6b5e4b", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")
        hw_row = tk.Frame(hw_box, bg="#f5eede")
        hw_row.pack(fill="x", pady=(4, 0))
        v_hwid = tk.StringVar(value=hwid)
        ttk.Entry(hw_row, textvariable=v_hwid, state="readonly", font=("Consolas", 11, "bold")).pack(side="left", fill="x", expand=True)

        v_err = tk.StringVar(value="")

        def copy_hwid():
            dlg.clipboard_clear()
            dlg.clipboard_append(hwid)
            v_err.set("📋 Đã copy Mã máy! Hãy gửi mã này cho tác giả để lấy Key.")

        ttk.Button(hw_row, text="📋 Copy Mã máy", command=copy_hwid).pack(side="left", padx=(8, 0))

        # Key input
        tk.Label(card, text="Nhập Key kích hoạt:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x")
        txt_key = tk.Text(card, height=4, font=("Consolas", 9), wrap="word", relief="solid", bd=1)
        txt_key.pack(fill="both", expand=True, pady=(4, 6))
        if self.license_info is not None and not exit_on_cancel:
            txt_key.insert("1.0", self.license_info.key)

        mid_btns = tk.Frame(card, bg="#fffdf7")
        mid_btns.pack(fill="x", pady=(0, 6))

        def paste_key():
            try:
                raw = dlg.clipboard_get()
                txt_key.delete("1.0", "end")
                txt_key.insert("1.0", extract_key_string(raw))
            except Exception:
                pass

        def load_qkey():
            fp = filedialog.askopenfilename(parent=dlg, title="Chọn file Key (.qkey / .txt)", filetypes=[("License Key", "*.qkey *.txt"), ("All files", "*.*")])
            if fp:
                try:
                    with open(fp, "r", encoding="utf-8") as f:
                        content = f.read()
                    txt_key.delete("1.0", "end")
                    txt_key.insert("1.0", extract_key_string(content))
                except Exception as exc:
                    v_err.set(f"Không đọc được file key: {exc}")

        ttk.Button(mid_btns, text="📋 Dán Key", command=paste_key).pack(side="left")
        ttk.Button(mid_btns, text="📂 Mở file .qkey", command=load_qkey).pack(side="left", padx=(8, 0))

        tk.Label(card, textvariable=v_err, bg="#fffdf7", fg="#b91c1c", font=("Segoe UI", 9, "bold"), justify="left", wraplength=840, anchor="w").pack(fill="x", pady=(2, 6))

        bot = tk.Frame(card, bg="#fffdf7")
        bot.pack(fill="x", pady=(0, 10))

        def do_activate():
            raw_key = txt_key.get("1.0", "end").strip()
            ok, msg, info = save_activated_license(raw_key)
            if not ok or info is None:
                v_err.set(f"❌ {msg}")
                return
            result_box["info"] = info
            self.license_info = info
            self.var_lic_badge.set(f"🔑 {info.expiry_label}")
            messagebox.showinfo("Kích hoạt thành công!", f"Đã mở khóa bản quyền sử dụng phần mềm.\n• Mã máy: {hwid}\n• Thời hạn: {info.expiry_label}", parent=dlg)
            dlg.destroy()

        ttk.Button(bot, text="🔓 KÍCH HOẠT SỬ DỤNG", style="Primary.TButton", command=do_activate).pack(side="left")
        cancel_lbl = "Thoát" if exit_on_cancel else "Đóng"
        ttk.Button(bot, text=cancel_lbl, style="Slate.TButton", command=dlg.destroy).pack(side="right")

        # Author contact footer directly underneath activation buttons
        self._build_author_footer(card, pack_side="bottom", pady=(6, 0), wrap_in_card=False)

        self._attach_responsive_scaling(dlg, base_w=1010, base_h=630, min_w=720, min_h=500)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        self.wait_window(dlg)
        return result_box["info"]

    def _check_update_on_startup(self):
        """Silently check GitHub/update URL in background, sync Update pill, and pop up if newer."""
        url = load_update_url()
        if not url:
            return

        def worker():
            try:
                mf = check_for_updates(url, timeout=6)
                self.after(0, lambda m=mf: self._on_startup_update_checked(m))
            except Exception:
                # Ignore offline / unreachable / no-release errors on startup
                pass

        threading.Thread(target=worker, daemon=True).start()

    def _sync_update_pill(self, mf):
        """Synchronize the header Update pill text & color to match the fetched GitHub release."""
        if not mf or not self.winfo_exists():
            return
        self._latest_update_manifest = mf
        if not (getattr(self, "lbl_upd", None) and self.lbl_upd.winfo_exists()):
            return
        cmp = compare_versions(mf.version, APP_VERSION)
        if cmp > 0:
            self.lbl_upd.config(text=f"🔔 Cập nhật v{mf.version}", fg="#b45309")
        elif cmp == 0:
            self.lbl_upd.config(text=f"✅ Cập nhật (v{mf.version})", fg="#15803d")
        else:
            self.lbl_upd.config(text=f"🔄 Cập nhật (v{APP_VERSION})", fg="#1d6fe8")

    def _on_click_update_pill(self):
        mf = self._latest_update_manifest
        if mf is not None and is_newer_version(mf.version, APP_VERSION):
            self._show_startup_update_notice(mf)
        else:
            self._open_update_dialog(initial_manifest=mf)

    def _on_startup_update_checked(self, mf):
        if not self.winfo_exists():
            return
        self._sync_update_pill(mf)
        if is_newer_version(mf.version, APP_VERSION) and not self._update_dialog_open:
            self._show_startup_update_notice(mf)

    def _finish_apply_update(self, dlg, file_path: str, mode: str, v_status=None):
        if mode in ("direct_zip_scheduled", "silent_installer_launched", "self_replace_scheduled"):
            if v_status is not None:
                v_status.set("✅ Tải xong! Đang cập nhật trực tiếp và tự mở lại ứng dụng...")
            dlg.after(450, lambda: (dlg.destroy() if dlg.winfo_exists() else None, self.destroy() if self.winfo_exists() else None))
        elif mode == "installer_launched":
            dlg.destroy()
            self.after(150, self.destroy)
        else:
            messagebox.showinfo("Đã mở bản mới", f"Đã chạy bản cập nhật:\n{file_path}", parent=dlg)

    def _start_download_update(self, dlg, mf, prog, v_status, lbl_st, set_busy_cb):
        """Shared download + SHA-256 verify + direct in-place apply worker for update dialogs."""
        import tempfile

        try:
            dl_url, sha, fname = pick_download_target(mf)
        except Exception as exc:
            messagebox.showerror("Không có file tải", str(exc), parent=dlg)
            return

        set_busy_cb(True)
        dest_exe = os.path.join(tempfile.gettempdir(), fname)
        v_status.set(f"⏳ Đang tải {fname}...")
        lbl_st.config(fg="#1d6fe8")

        def prog_cb(done_b: int, total_b: int):
            pct = int(done_b * 100 / total_b) if total_b > 0 else 50
            mb_done = done_b / (1024 * 1024)
            mb_tot = total_b / (1024 * 1024) if total_b > 0 else 0
            txt_p = (
                f"⏳ Đang tải bản cập nhật v{mf.version}: {pct}% ({mb_done:.1f}/{mb_tot:.1f} MB)"
                if mb_tot
                else f"⏳ Đang tải: {mb_done:.1f} MB"
            )
            dlg.after(0, lambda p=pct, t=txt_p: (prog.configure(value=p), v_status.set(t)) if dlg.winfo_exists() else None)

        def on_downloaded(exe_file: str):
            if not dlg.winfo_exists():
                return
            prog.configure(value=100)
            v_status.set("✅ Tải xong! Đang tiến hành cập nhật trực tiếp...")
            lbl_st.config(fg="#15803d")
            try:
                mode = apply_exe_update(exe_file)
                self._finish_apply_update(dlg, exe_file, mode, v_status=v_status)
            except Exception as exc:
                on_dl_err(str(exc))

        def on_dl_err(err_msg: str):
            if not dlg.winfo_exists():
                return
            set_busy_cb(False)
            v_status.set(f"❌ Lỗi tải cập nhật: {err_msg}")
            lbl_st.config(fg="#b91c1c")

        def dl_worker():
            try:
                download_update_file(dl_url, dest_exe, progress_cb=prog_cb, expected_sha256=sha)
                dlg.after(0, lambda p=dest_exe: on_downloaded(p))
            except Exception as exc:
                dlg.after(0, lambda e=str(exc): on_dl_err(e))

        threading.Thread(target=dl_worker, daemon=True).start()

    def _show_startup_update_notice(self, mf):
        """Show clean GitHub Release Update Notification popup immediately upon startup."""
        if self._update_dialog_open:
            return
        self._update_dialog_open = True

        dlg = tk.Toplevel(self)
        dlg.title(f"Thông báo cập nhật mới v{mf.version} - {APP_DISPLAY_NAME}")
        dlg.configure(bg="#efe6d2")
        if getattr(self, "_app_icon_img", None):
            try:
                dlg.iconphoto(False, self._app_icon_img)
            except Exception:
                pass
        dlg.transient(self)
        dlg.grab_set()
        dlg.lift()
        dlg.focus_force()

        card = tk.Frame(dlg, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=20, pady=16)
        card.pack(fill="both", expand=True, padx=14, pady=14)

        # Top Release highlight banner (GitHub URL hidden; checked silently in background)
        banner = tk.Frame(card, bg="#eff6ff", highlightbackground="#bfdbfe", highlightthickness=1, padx=14, pady=10)
        banner.pack(fill="x", pady=(0, 12))

        if getattr(self, "_header_logo_img", None):
            tk.Label(banner, image=self._header_logo_img, bg="#eff6ff", bd=0).pack(side="left", padx=(0, 12))

        banner_txt = tk.Frame(banner, bg="#eff6ff")
        banner_txt.pack(side="left", fill="x", expand=True)
        tk.Label(
            banner_txt,
            text=f"🔔 ĐÃ CÓ BẢN CẬP NHẬT MỚI (v{mf.version})",
            bg="#eff6ff",
            fg="#1d4ed8",
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(fill="x")

        rel_title = getattr(mf, "title", "") or f"{APP_DISPLAY_NAME} v{mf.version}"
        meta_line = f"{rel_title}  •  Phát hành: {mf.release_date or 'Mới nhất'}"
        tk.Label(
            banner_txt,
            text=meta_line,
            bg="#eff6ff",
            fg="#475569",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x", pady=(2, 0))

        # Side-by-side Version Comparison cards
        cmp_row = tk.Frame(card, bg="#fffdf7")
        cmp_row.pack(fill="x", pady=(0, 10))
        cmp_row.columnconfigure(0, weight=1)
        cmp_row.columnconfigure(1, minsize=36)
        cmp_row.columnconfigure(2, weight=1)

        cur_box = tk.Frame(cmp_row, bg="#f5eede", highlightbackground="#d8cbb0", highlightthickness=1, padx=12, pady=8)
        cur_box.grid(row=0, column=0, sticky="ew")
        tk.Label(cur_box, text="Phiên bản hiện tại", bg="#f5eede", fg="#6b5e4b", font=("Segoe UI", 9)).pack()
        tk.Label(cur_box, text=f"v{APP_VERSION}", bg="#f5eede", fg="#3d3222", font=("Segoe UI", 13, "bold")).pack()

        tk.Label(cmp_row, text="➔", bg="#fffdf7", fg="#1d6fe8", font=("Segoe UI", 14, "bold")).grid(row=0, column=1)

        new_box = tk.Frame(cmp_row, bg="#ecfdf5", highlightbackground="#86efac", highlightthickness=1, padx=12, pady=8)
        new_box.grid(row=0, column=2, sticky="ew")
        tk.Label(new_box, text="Phiên bản mới nhất", bg="#ecfdf5", fg="#166534", font=("Segoe UI", 9)).pack()
        tk.Label(new_box, text=f"v{mf.version}", bg="#ecfdf5", fg="#15803d", font=("Segoe UI", 13, "bold")).pack()

        # Release notes verbatim from server
        tk.Label(
            card,
            text=f"Nội dung cập nhật (v{mf.version}):",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x")
        txt_notes = tk.Text(card, height=6, font=("Segoe UI", 9), bg="#fffdf7", fg="#3d3222", wrap="word", relief="solid", bd=1, padx=8, pady=6)
        txt_notes.pack(fill="both", expand=True, pady=(4, 8))
        txt_notes.insert("1.0", mf.notes or f"Phiên bản mới v{mf.version} đã sẵn sàng cập nhật.")
        txt_notes.config(state="disabled")

        tk.Label(
            card,
            text=f"🔑 Bản quyền ({self.license_info.expiry_label if self.license_info else 'máy này'}) sẽ được giữ nguyên hoàn toàn khi cập nhật.",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))

        v_st = tk.StringVar(value=f"Bấm '⬇ Cập nhật ngay' để tải và nâng cấp trực tiếp lên v{mf.version} (không cần cài lại).")
        lbl_st = tk.Label(card, textvariable=v_st, bg="#fffdf7", fg="#1d6fe8", font=("Segoe UI", 9, "bold"), anchor="w", wraplength=540, justify="left")
        lbl_st.pack(fill="x", pady=(0, 4))

        prog = ttk.Progressbar(card, mode="determinate", maximum=100, value=0)
        prog.pack(fill="x", pady=(0, 10))

        btn_bar = tk.Frame(card, bg="#fffdf7")
        btn_bar.pack(fill="x")

        btn_update = ttk.Button(btn_bar, text="⬇ Cập nhật ngay", style="Primary.TButton")
        btn_later = ttk.Button(btn_bar, text="Để sau", style="Slate.TButton", command=dlg.destroy)
        btn_update.pack(side="left")
        btn_later.pack(side="right")

        def set_busy(busy: bool):
            st = "disabled" if busy else "normal"
            btn_update.config(state=st)
            btn_later.config(state=st)

        btn_update.config(command=lambda: self._start_download_update(dlg, mf, prog, v_st, lbl_st, set_busy))

        self._attach_responsive_scaling(dlg, base_w=640, base_h=500, min_w=500, min_h=400)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        try:
            self.wait_window(dlg)
        finally:
            self._update_dialog_open = False

    def _open_update_dialog(self, initial_manifest=None, startup_popup: bool = False):
        """Show Software Version Info & Direct Online Update modal."""
        if self._update_dialog_open:
            return
        self._update_dialog_open = True

        has_new_init = initial_manifest is not None and is_newer_version(initial_manifest.version, APP_VERSION)

        dlg = tk.Toplevel(self)
        if has_new_init:
            dlg.title(f"🎉 Có bản cập nhật mới v{initial_manifest.version} - {APP_DISPLAY_NAME}")
        else:
            dlg.title(f"Cập nhật phần mềm - {APP_DISPLAY_NAME}")
        dlg.configure(bg="#efe6d2")
        if getattr(self, "_app_icon_img", None):
            try:
                dlg.iconphoto(False, self._app_icon_img)
            except Exception:
                pass
        dlg.transient(self)
        dlg.grab_set()

        card = tk.Frame(dlg, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=20, pady=16)
        card.pack(fill="both", expand=True, padx=14, pady=14)

        hdr_title = (
            f"🎉 ĐÃ CÓ PHIÊN BẢN MỚI v{initial_manifest.version}!"
            if has_new_init
            else "🔄 THÔNG TIN PHIÊN BẢN & CẬP NHẬT PHẦN MỀM"
        )
        tk.Label(
            card,
            text=hdr_title,
            bg="#fffdf7",
            fg="#1d6fe8" if has_new_init else "#2c2419",
            font=("Segoe UI", 13, "bold"),
            anchor="w",
        ).pack(fill="x")

        # Current version info card
        info_box = tk.Frame(card, bg="#f5eede", highlightbackground="#d8cbb0", highlightthickness=1, padx=14, pady=10)
        info_box.pack(fill="x", pady=(10, 10))
        def _format_info_lines(mf=None) -> str:
            if mf is not None and is_newer_version(mf.version, APP_VERSION):
                ver_tail = f"  →  Phiên bản mới nhất: v{mf.version} ({mf.release_date or 'Mới nhất'})"
            elif mf is not None:
                ver_tail = f"  •  Máy chủ: v{mf.version}"
            else:
                ver_tail = f"  (Phát hành: {APP_RELEASE_DATE})"
            return (
                f"• Tên phần mềm: {APP_DISPLAY_NAME}\n"
                f"• Phiên bản hiện tại: v{APP_VERSION}{ver_tail}\n"
                f"• Tác giả: {APP_AUTHOR}  •  Chế độ: {get_runtime_mode_label()}\n"
                f"• Bản quyền máy này: {self.license_info.expiry_label if self.license_info else 'Chưa kích hoạt'} (được giữ nguyên khi cập nhật)"
            )

        v_info_lines = tk.StringVar(value=_format_info_lines(initial_manifest))
        tk.Label(
            info_box,
            textvariable=v_info_lines,
            bg="#f5eede",
            fg="#3d3222",
            font=("Segoe UI", 9, "bold"),
            justify="left",
            anchor="w",
        ).pack(fill="x")

        lbl_notes_hdr = tk.Label(
            card,
            text=f"Điểm mới trong phiên bản v{initial_manifest.version}:" if has_new_init else f"Điểm mới trong phiên bản v{APP_VERSION}:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        )
        lbl_notes_hdr.pack(fill="x")
        txt_notes = tk.Text(card, height=5, font=("Segoe UI", 9), bg="#fffdf7", fg="#4b3f2f", wrap="word", relief="solid", bd=1)
        txt_notes.pack(fill="both", expand=True, pady=(3, 10))
        init_notes = (initial_manifest.notes or f"Phiên bản mới v{initial_manifest.version}") if has_new_init else APP_CHANGELOG
        txt_notes.insert("1.0", init_notes)
        txt_notes.config(state="disabled")

        # Online update section (URL runs silently in background, hidden from UI)
        online_box = tk.Frame(card, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=12, pady=10)
        online_box.pack(fill="x", pady=(0, 10))
        tk.Label(
            online_box,
            text="Kiểm tra & Cập nhật phần mềm trực tuyến:",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 9, "bold"),
            anchor="w",
        ).pack(fill="x")

        if has_new_init:
            init_status = f"🎉 Đã có phiên bản mới v{initial_manifest.version} ({initial_manifest.release_date})! Bấm '⬇ Cập nhật trực tiếp' để nâng cấp."
        elif initial_manifest is not None and compare_versions(initial_manifest.version, APP_VERSION) == 0:
            init_status = f"✅ Bạn đang dùng phiên bản mới nhất (v{initial_manifest.version})."
        elif initial_manifest is not None:
            init_status = f"ℹ️ Bạn đang dùng phiên bản mới hơn máy chủ (v{APP_VERSION})."
        else:
            init_status = "Bấm 'Kiểm tra bản mới' để kiểm tra và cập nhật trực tiếp."
        v_upd_status = tk.StringVar(value=init_status)
        lbl_st = tk.Label(
            online_box,
            textvariable=v_upd_status,
            bg="#fffdf7",
            fg="#1d6fe8" if has_new_init else "#166534",
            font=("Segoe UI", 9, "bold"),
            justify="left",
            wraplength=630,
            anchor="w",
        )
        lbl_st.pack(fill="x", pady=(4, 6))

        prog = ttk.Progressbar(online_box, mode="determinate", maximum=100, value=0)
        prog.pack(fill="x", pady=(0, 8))

        state_box = {"manifest": initial_manifest if has_new_init else None}

        btn_row = tk.Frame(online_box, bg="#fffdf7")
        btn_row.pack(fill="x")

        btn_check = ttk.Button(btn_row, text="🌐 Kiểm tra bản mới")
        btn_dl_install = ttk.Button(
            btn_row,
            text="⬇ Cập nhật trực tiếp",
            style="Primary.TButton",
            state="normal" if has_new_init else "disabled",
        )
        btn_check.pack(side="left")
        btn_dl_install.pack(side="left", padx=(10, 0))

        def do_check():
            url = load_update_url()
            if not url:
                messagebox.showinfo(
                    "Chưa cấu hình máy chủ",
                    "Chưa có địa chỉ máy chủ cập nhật.",
                    parent=dlg,
                )
                return
            btn_check.config(state="disabled")
            btn_dl_install.config(state="disabled")
            v_upd_status.set("⏳ Đang kết nối máy chủ kiểm tra phiên bản mới...")

            def worker():
                try:
                    mf = check_for_updates(url)
                    dlg.after(0, lambda m=mf: on_checked(m))
                except Exception as exc:
                    dlg.after(0, lambda e=str(exc): on_check_err(e))

            threading.Thread(target=worker, daemon=True).start()

        def on_checked(mf):
            if not dlg.winfo_exists():
                return
            btn_check.config(state="normal")
            state_box["manifest"] = mf
            self._sync_update_pill(mf)
            v_info_lines.set(_format_info_lines(mf))
            if is_newer_version(mf.version, APP_VERSION):
                lbl_notes_hdr.config(text=f"Điểm mới trong phiên bản v{mf.version}:")
                v_upd_status.set(f"🎉 Đã có phiên bản mới v{mf.version} ({mf.release_date})! Bấm '⬇ Cập nhật trực tiếp' để nâng cấp.")
                lbl_st.config(fg="#1d6fe8")
                txt_notes.config(state="normal")
                txt_notes.delete("1.0", "end")
                txt_notes.insert("1.0", mf.notes or f"Phiên bản mới v{mf.version}")
                txt_notes.config(state="disabled")
                btn_dl_install.config(state="normal")
            elif compare_versions(mf.version, APP_VERSION) == 0:
                v_upd_status.set(f"✅ Bạn đang dùng phiên bản mới nhất (v{mf.version}).")
                lbl_st.config(fg="#15803d")
            else:
                v_upd_status.set(f"ℹ️ Bạn đang dùng phiên bản mới hơn máy chủ (v{APP_VERSION}).")
                lbl_st.config(fg="#1d6fe8")

        def on_check_err(err_msg: str):
            if not dlg.winfo_exists():
                return
            btn_check.config(state="normal")
            v_upd_status.set(f"❌ {err_msg}")
            lbl_st.config(fg="#b91c1c")

        def do_download_and_apply():
            mf = state_box.get("manifest")
            if not mf:
                return
            self._start_download_update(
                dlg,
                mf,
                prog,
                v_upd_status,
                lbl_st,
                lambda busy: (
                    btn_check.config(state="disabled" if busy else "normal"),
                    btn_dl_install.config(state="disabled" if busy else "normal"),
                ),
            )

        btn_check.config(command=do_check)
        btn_dl_install.config(command=do_download_and_apply)

        bottom_bar = tk.Frame(card, bg="#fffdf7")
        bottom_bar.pack(fill="x", pady=(2, 0))
        close_txt = "Để sau" if startup_popup and has_new_init else "Đóng"
        ttk.Button(bottom_bar, text=close_txt, style="Slate.TButton", command=dlg.destroy).pack(side="right")

        self._attach_responsive_scaling(dlg, base_w=720, base_h=530, min_w=560, min_h=420)
        dlg.protocol("WM_DELETE_WINDOW", dlg.destroy)
        try:
            self.wait_window(dlg)
        finally:
            self._update_dialog_open = False


if __name__ == "__main__":
    app = AutoGiaoAnApp()
    app.mainloop()
