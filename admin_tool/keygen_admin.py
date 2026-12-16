# -*- coding: utf-8 -*-
"""
Author-Only KeyGen & License Database Manager (`KeyGen_Admin.exe`) for Quản Lý Lớp Học.
DO NOT distribute this executable to end-users — it holds the private Ed25519 signing seed.
"""

from __future__ import annotations

import base64
import datetime
import json
import os
import secrets
import struct
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = os.path.dirname(APP_DIR)

ROOT_DIR = BUNDLE_DIR if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)
if os.path.dirname(ROOT_DIR) not in sys.path:
    sys.path.insert(0, os.path.dirname(ROOT_DIR))

from admin_tool.db import (
    delete_license,
    export_licenses_excel,
    get_default_db_path,
    init_db,
    insert_license,
    list_licenses,
    set_license_status,
)
from core.ed25519 import publickey_from_seed, sign_with_seed
from core.license_manager import (
    ED25519_PUBLIC_KEY_HEX,
    _KEY_PREFIX,
    _LICENSE_EPOCH,
    _OPEN_HWID_DIGEST,
    _PAYLOAD_FMT,
    get_machine_hwid,
    hwid_digest8,
    normalize_hwid,
)

SUPABASE_SQL_GUIDE = """-- Câu lệnh SQL tạo bảng quản lý bản quyền trên Supabase (PostgreSQL):
CREATE TABLE IF NOT EXISTS public.licenses (
  id BIGSERIAL PRIMARY KEY,
  license_key TEXT UNIQUE NOT NULL,
  serial_id BIGINT NOT NULL,
  customer_name TEXT NOT NULL,
  contact TEXT DEFAULT '',
  hwid TEXT NOT NULL,
  max_devices INT DEFAULT 1,
  expires_at DATE NULL,          -- NULL = Vĩnh viễn
  is_revoked BOOLEAN DEFAULT FALSE,
  note TEXT DEFAULT '',
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_licenses_hwid ON public.licenses (hwid);
"""


def _load_private_seed() -> bytes:
    candidates = [
        os.path.join(APP_DIR, "private_seed.json"),
        os.path.join(BUNDLE_DIR, "admin_tool", "private_seed.json"),
        os.path.join(BUNDLE_DIR, "private_seed.json"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "private_seed.json"),
    ]
    for p in candidates:
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                data = json.load(f)
            seed = bytes.fromhex(data["seed_hex"])
            if publickey_from_seed(seed).hex() != ED25519_PUBLIC_KEY_HEX:
                raise RuntimeError("Private seed không khớp với Public Key trong core/license_manager.py!")
            return seed
    raise FileNotFoundError("Không tìm thấy file private_seed.json để ký Key!")


def sign_license_key(hwid: str, days_valid: int, max_devices: int, open_key: bool = False) -> tuple[str, str, int, str, str]:
    """
    Create signed offline license key: QLH1-<base64url(17B payload + 64B Ed25519 sig)>.
    Returns (key_str, norm_hwid_or_open, serial_id, expiry_iso, expiry_label).
    """
    seed = _load_private_seed()
    if open_key:
        digest8 = _OPEN_HWID_DIGEST
        hwid_stored = "MỌI MÁY (Không khóa HWID)"
    else:
        norm = normalize_hwid(hwid)
        if not norm:
            raise ValueError("Mã máy (HWID) không hợp lệ! Định dạng chuẩn: QLH-XXXX-XXXX-XXXX-XXXX")
        digest8 = hwid_digest8(norm)
        hwid_stored = norm

    if days_valid <= 0:
        expiry_days = 0
        expiry_iso = ""
        expiry_label = "Vĩnh viễn"
    else:
        exp_dt = datetime.date.today() + datetime.timedelta(days=days_valid)
        expiry_days = max(1, (exp_dt - _LICENSE_EPOCH).days)
        expiry_iso = exp_dt.strftime("%Y-%m-%d")
        expiry_label = exp_dt.strftime("%d/%m/%Y")

    serial_id = secrets.randbelow(2**31 - 1) + 1
    payload = struct.pack(_PAYLOAD_FMT, b"Q1", digest8, expiry_days, max(1, min(255, int(max_devices))), serial_id)
    sig = sign_with_seed(seed, payload)
    token = base64.urlsafe_b64encode(payload + sig).decode("ascii").rstrip("=")
    return f"{_KEY_PREFIX}{token}", hwid_stored, serial_id, expiry_iso, expiry_label


class KeyGenAdminApp(tk.Tk):
    def __init__(self):
        try:
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
            windll.shell32.SetCurrentProcessExplicitAppUserModelID("NguyenThanh.QuanLyLopHoc.KeyGenAdmin.1")
        except Exception:
            pass

        super().__init__()
        self.title("Quản Lý Cấp Key Bản Quyền - Nguyễn Thanh (Admin Only)")
        self.geometry("1040x780")
        self.minsize(920, 680)
        self.configure(bg="#efe6d2")

        self.db_path = get_default_db_path(APP_DIR if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__)))
        init_db(self.db_path)

        self.var_name = tk.StringVar()
        self.var_contact = tk.StringVar()
        self.var_hwid = tk.StringVar()
        self.var_open_key = tk.BooleanVar(value=False)
        self.var_duration = tk.StringVar(value="Vĩnh viễn")
        self.var_custom_days = tk.IntVar(value=30)
        self.var_max_dev = tk.IntVar(value=1)
        self.var_note = tk.StringVar()
        self.var_out_key = tk.StringVar()
        self.var_exp_preview = tk.StringVar(value="Hạn dự kiến: Vĩnh viễn")
        self.var_search = tk.StringVar()
        self.var_status = tk.StringVar(value=f"Database SQLite sẵn sàng: {self.db_path}")

        self._rows_cache = []
        self._apply_icons()
        self._setup_styles()
        self._build_ui()
        self._reload_table()

    def _apply_icons(self):
        assets_dir = os.path.join(BUNDLE_DIR, "assets")
        if not os.path.exists(assets_dir):
            assets_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")
        png = os.path.join(assets_dir, "app_icon.png")
        ico = os.path.join(assets_dir, "app_icon.ico")
        if os.path.exists(png):
            try:
                self._ico_img = tk.PhotoImage(file=png)
                self.iconphoto(True, self._ico_img)
            except Exception:
                pass
        if os.path.exists(ico):
            try:
                import ctypes
                u32 = ctypes.windll.user32
                hwnd = u32.GetAncestor(self.winfo_id(), 2) or self.winfo_id()
                h_sm = u32.LoadImageW(None, ico, 1, 16, 16, 0x0010)
                h_bg = u32.LoadImageW(None, ico, 1, 64, 64, 0x0010)
                if h_sm:
                    u32.SendMessageW(hwnd, 0x0080, 0, h_sm)
                if h_bg:
                    u32.SendMessageW(hwnd, 0x0080, 1, h_bg)
            except Exception:
                pass

    def _setup_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#fffdf7")
        style.configure("Cream.TFrame", background="#fbf7ec")
        style.configure("TCheckbutton", background="#fffdf7", font=("Segoe UI", 9), foreground="#2c2419")
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25, background="#fffdf7", fieldbackground="#fffdf7")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"), background="#f5eede", foreground="#3d3222")
        style.configure("Pri.TButton", font=("Segoe UI", 9, "bold"), padding=(14, 7), background="#1d72e8", foreground="#ffffff")
        style.map("Pri.TButton", background=[("active", "#155ec2")])
        style.configure("Suc.TButton", font=("Segoe UI", 9, "bold"), padding=(11, 6), background="#16a34a", foreground="#ffffff")
        style.map("Suc.TButton", background=[("active", "#15803d")])
        style.configure("Sec.TButton", font=("Segoe UI", 9, "bold"), padding=(10, 5), background="#f5eede", foreground="#3d3222")
        style.map("Sec.TButton", background=[("active", "#e8dcc2")])
        style.configure("Dan.TButton", font=("Segoe UI", 9, "bold"), padding=(10, 5), background="#dc2626", foreground="#ffffff")
        style.map("Dan.TButton", background=[("active", "#b91c1c")])

    def _build_ui(self):
        outer = tk.Frame(self, bg="#efe6d2", padx=14, pady=12)
        outer.pack(fill="both", expand=True)

        # Header
        hdr = tk.Frame(outer, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=14, pady=10)
        hdr.pack(fill="x", pady=(0, 8))
        tk.Label(
            hdr,
            text="🔐 QUẢN LÝ KEY BẢN QUYỀN & DATABASE (DÀNH RIÊNG CHO TÁC GIẢ)",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 12, "bold"),
        ).pack(side="left")
        tk.Label(
            hdr,
            text="Công nghệ Ed25519 Offline • Không cần Internet",
            bg="#f5eede",
            fg="#78350f",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=4,
        ).pack(side="right")

        nb = ttk.Notebook(outer)
        nb.pack(fill="both", expand=True)

        tab_gen = tk.Frame(nb, bg="#fbf7ec", padx=10, pady=10)
        tab_guide = tk.Frame(nb, bg="#fbf7ec", padx=10, pady=10)
        nb.add(tab_gen, text="  🔑 Cấp Key & Quản lý Database (SQLite)  ")
        nb.add(tab_guide, text="  🗄 Hướng dẫn Setup Database & Cloud (Supabase)  ")

        # --- TAB 1 ---
        form = tk.Frame(tab_gen, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=14, pady=12)
        form.pack(fill="x", pady=(0, 8))
        form.columnconfigure(1, weight=1)
        form.columnconfigure(3, weight=1)

        # Row 0: Name & Contact
        tk.Label(form, text="Họ tên giáo viên / Khách:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).grid(row=0, column=0, sticky="w", pady=3)
        ttk.Entry(form, textvariable=self.var_name).grid(row=0, column=1, sticky="ew", padx=(6, 16), pady=3)
        tk.Label(form, text="SĐT / Zalo / Facebook:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky="w", pady=3)
        ttk.Entry(form, textvariable=self.var_contact).grid(row=0, column=3, sticky="ew", padx=(6, 0), pady=3)

        # Row 1: HWID + helper buttons
        tk.Label(form, text="Mã máy (HWID):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, sticky="w", pady=3)
        hwid_box = tk.Frame(form, bg="#fffdf7")
        hwid_box.grid(row=1, column=1, columnspan=3, sticky="ew", padx=(6, 0), pady=3)
        self.ent_hwid = ttk.Entry(hwid_box, textvariable=self.var_hwid, width=30, font=("Consolas", 10, "bold"))
        self.ent_hwid.pack(side="left", fill="x", expand=True)
        ttk.Button(hwid_box, text="📋 Dán HWID", style="Sec.TButton", command=self._paste_hwid).pack(side="left", padx=(6, 0))
        ttk.Button(hwid_box, text="💻 Lấy HWID máy này", style="Sec.TButton", command=lambda: self.var_hwid.set(get_machine_hwid())).pack(side="left", padx=(6, 10))
        ttk.Checkbutton(hwid_box, text="Mở mọi máy (không khóa HWID)", variable=self.var_open_key, command=self._toggle_open_key).pack(side="left")

        # Row 2: Duration + Max devices + Note
        tk.Label(form, text="Thời hạn bản quyền:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).grid(row=2, column=0, sticky="w", pady=3)
        dur_box = tk.Frame(form, bg="#fffdf7")
        dur_box.grid(row=2, column=1, columnspan=3, sticky="ew", padx=(6, 0), pady=3)
        cb_dur = ttk.Combobox(
            dur_box,
            textvariable=self.var_duration,
            values=["Vĩnh viễn", "30 ngày", "90 ngày", "180 ngày", "1 năm (365 ngày)", "Tùy chỉnh số ngày"],
            state="readonly",
            width=18,
        )
        cb_dur.pack(side="left")
        cb_dur.bind("<<ComboboxSelected>>", lambda _e: self._update_expiry_preview())
        tk.Label(dur_box, text="Số ngày:", bg="#fffdf7", fg="#6b5e4b", font=("Segoe UI", 9)).pack(side="left", padx=(8, 3))
        self.sp_days = ttk.Spinbox(dur_box, from_=1, to=3650, width=5, textvariable=self.var_custom_days, command=self._update_expiry_preview)
        self.sp_days.pack(side="left")
        self.sp_days.bind("<KeyRelease>", lambda _e: self._update_expiry_preview())
        tk.Label(dur_box, textvariable=self.var_exp_preview, bg="#fffdf7", fg="#b45309", font=("Segoe UI", 9, "bold")).pack(side="left", padx=(10, 14))

        tk.Label(dur_box, text="Số máy tối đa:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Spinbox(dur_box, from_=1, to=99, width=4, textvariable=self.var_max_dev).pack(side="left", padx=(4, 12))
        tk.Label(dur_box, text="Ghi chú:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Entry(dur_box, textvariable=self.var_note).pack(side="left", fill="x", expand=True, padx=(4, 0))

        # Row 3: Action + Generated Key Box
        gen_row = tk.Frame(form, bg="#fffdf7")
        gen_row.grid(row=3, column=0, columnspan=4, sticky="ew", pady=(8, 2))
        ttk.Button(gen_row, text="⚡ TẠO KEY & LƯU DATABASE", style="Pri.TButton", command=self._generate_and_save).pack(side="left")
        ttk.Entry(gen_row, textvariable=self.var_out_key, state="readonly", font=("Consolas", 9, "bold")).pack(side="left", fill="x", expand=True, padx=(10, 6))
        ttk.Button(gen_row, text="📋 Copy Key", style="Suc.TButton", command=self._copy_key).pack(side="left")
        ttk.Button(gen_row, text="💬 Copy tin nhắn gửi khách", style="Sec.TButton", command=self._copy_customer_msg).pack(side="left", padx=(6, 0))
        ttk.Button(gen_row, text="💾 Lưu .qkey", style="Sec.TButton", command=self._export_qkey).pack(side="left", padx=(6, 0))

        # Status Bar
        st_bar = tk.Frame(tab_gen, bg="#eef7ee", highlightbackground="#bbf7d0", highlightthickness=1, padx=10, pady=5)
        st_bar.pack(fill="x", pady=(0, 8))
        tk.Label(st_bar, textvariable=self.var_status, bg="#eef7ee", fg="#166534", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")

        # Database Records Card
        db_card = tk.Frame(tab_gen, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=12, pady=10)
        db_card.pack(fill="both", expand=True)

        top_db = tk.Frame(db_card, bg="#fffdf7")
        top_db.pack(fill="x", pady=(0, 6))
        tk.Label(top_db, text="Danh sách Key đã cấp (SQLite):", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold")).pack(side="left")
        ttk.Entry(top_db, textvariable=self.var_search, width=28).pack(side="left", padx=(14, 4))
        ttk.Button(top_db, text="🔍 Tìm", style="Sec.TButton", command=self._reload_table).pack(side="left")
        ttk.Button(top_db, text="↺ Tất cả", style="Sec.TButton", command=lambda: (self.var_search.set(""), self._reload_table())).pack(side="left", padx=(4, 0))
        ttk.Button(top_db, text="📊 Xuất Excel", style="Suc.TButton", command=self._export_excel).pack(side="right")

        cols = ("id", "name", "contact", "hwid", "exp", "dev", "status", "created", "note")
        wrap = tk.Frame(db_card, bg="#fffdf7")
        wrap.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="browse")
        headers = [
            ("id", "ID", 42, False),
            ("name", "Họ tên khách", 160, True),
            ("contact", "Zalo / SĐT", 125, False),
            ("hwid", "Mã máy (HWID)", 185, False),
            ("exp", "Hạn dùng", 88, False),
            ("dev", "Số máy", 58, False),
            ("status", "Trạng thái", 110, False),
            ("created", "Ngày cấp", 132, False),
            ("note", "Ghi chú", 120, True),
        ]
        for cid, lbl, w, st in headers:
            self.tree.heading(cid, text=lbl)
            self.tree.column(cid, width=w, minwidth=max(40, w // 2), stretch=st, anchor="w")
        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        self.tree.tag_configure("active", background="#f0fdf4")
        self.tree.tag_configure("revoked", background="#fef2f2")

        bot_db = tk.Frame(db_card, bg="#fffdf7")
        bot_db.pack(fill="x", pady=(8, 0))
        ttk.Button(bot_db, text="📋 Copy Key dòng chọn", style="Sec.TButton", command=self._copy_selected_key).pack(side="left")
        ttk.Button(bot_db, text="🔄 Nạp lên để gia hạn / cấp lại", style="Sec.TButton", command=self._load_selected_to_form).pack(side="left", padx=(6, 0))
        ttk.Button(bot_db, text="🚫 Đánh dấu Thu hồi", style="Sec.TButton", command=lambda: self._set_selected_status("revoked")).pack(side="left", padx=(6, 0))
        ttk.Button(bot_db, text="✅ Khôi phục", style="Sec.TButton", command=lambda: self._set_selected_status("active")).pack(side="left", padx=(6, 0))
        ttk.Button(bot_db, text="🗑 Xóa dòng", style="Dan.TButton", command=self._delete_selected).pack(side="right")

        self._update_expiry_preview()

        # --- TAB 2: Setup Guide ---
        guide_card = tk.Frame(tab_guide, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=16, pady=14)
        guide_card.pack(fill="both", expand=True)
        tk.Label(
            guide_card,
            text="HƯỚNG DẪN MÔI TRƯỜNG DATABASE & QUẢN LÝ BẢN QUYỀN",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 11, "bold"),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))

        guide_text = (
            "1. DATABASE MẶC ĐỊNH ĐANG CHẠY (SQLite — KHÔNG CẦN CÀI ĐẶT THÊM):\n"
            f"   • File database hiện tại: {self.db_path}\n"
            "   • Toàn bộ lịch sử cấp Key, tên giáo viên, mã máy HWID, hạn dùng được lưu tự động vào file .db này.\n"
            "   • Sao lưu rất đơn giản: Chỉ cần copy file license_admin.db sang Google Drive / USB hoặc bấm 'Xuất Excel'.\n"
            "   • Lưu ý bảo mật: CHỈ gửi AutoGhepGiaoAnTuan.exe hoặc CaiDat_QuanLyLopHoc.exe cho người dùng.\n"
            "     KHÔNG gửi KeyGen_Admin.exe hoặc file private_seed.json cho người khác!\n\n"
            "2. KHI NÀO CẦN NÂNG CẤP LÊN CLOUD DATABASE (SUPABASE MIỄN PHÍ)?\n"
            "   • Khi bạn muốn thu hồi/khóa key từ xa ngay lập tức hoặc quản lý trên nhiều máy Admin.\n"
            "   • Các bước setup Supabase (miễn phí 500MB PostgreSQL):\n"
            "     - Bước 1: Truy cập https://supabase.com -> Sign in -> New Project (tạo Project mới, chọn Region Singapore).\n"
            "     - Bước 2: Vào mục SQL Editor bên trái -> New Query -> dán câu lệnh SQL bên dưới rồi bấm Run.\n"
            "     - Bước 3: Vào Project Settings -> API để lấy Project URL và anon/service_role key.\n"
        )
        tk.Label(guide_card, text=guide_text, bg="#fffdf7", fg="#3d3222", font=("Segoe UI", 9), justify="left", anchor="w").pack(fill="x")

        sql_box = tk.Text(guide_card, height=14, font=("Consolas", 9), bg="#f8fafc", fg="#1e293b", relief="solid", bd=1)
        sql_box.pack(fill="both", expand=True, pady=(6, 8))
        sql_box.insert("1.0", SUPABASE_SQL_GUIDE)
        sql_box.config(state="disabled")

        btn_g = tk.Frame(guide_card, bg="#fffdf7")
        btn_g.pack(fill="x")
        ttk.Button(btn_g, text="📋 Copy câu lệnh SQL Supabase", style="Pri.TButton", command=lambda: self._copy_text(SUPABASE_SQL_GUIDE, "Đã copy câu lệnh SQL Supabase!")).pack(side="left")
        ttk.Button(btn_g, text="📂 Mở thư mục chứa Database SQLite", style="Sec.TButton", command=lambda: subprocess.Popen(["explorer", "/select,", os.path.normpath(self.db_path)])).pack(side="left", padx=(8, 0))

    def _toggle_open_key(self):
        self.ent_hwid.config(state="disabled" if self.var_open_key.get() else "normal")

    def _paste_hwid(self):
        try:
            txt = self.clipboard_get().strip()
            norm = normalize_hwid(txt)
            self.var_hwid.set(norm or txt)
        except Exception:
            pass

    def _selected_days(self) -> int:
        choice = self.var_duration.get()
        mapping = {
            "Vĩnh viễn": 0,
            "30 ngày": 30,
            "90 ngày": 90,
            "180 ngày": 180,
            "1 năm (365 ngày)": 365,
        }
        if choice in mapping:
            return mapping[choice]
        try:
            return max(1, int(self.var_custom_days.get()))
        except Exception:
            return 30

    def _update_expiry_preview(self):
        days = self._selected_days()
        if days <= 0:
            self.var_exp_preview.set("Hạn dự kiến: Vĩnh viễn")
        else:
            exp = datetime.date.today() + datetime.timedelta(days=days)
            self.var_exp_preview.set(f"Hạn dự kiến: {exp:%d/%m/%Y} ({days} ngày)")

    def _generate_and_save(self):
        name = self.var_name.get().strip()
        if not name:
            messagebox.showwarning("Thiếu thông tin", "Vui lòng nhập Tên giáo viên / Người nhận key.")
            return
        open_key = self.var_open_key.get()
        hwid = self.var_hwid.get().strip()
        days = self._selected_days()
        try:
            max_dev = max(1, int(self.var_max_dev.get()))
        except Exception:
            max_dev = 1

        try:
            key_str, hwid_stored, serial_id, exp_iso, exp_lbl = sign_license_key(hwid, days, max_dev, open_key=open_key)
        except Exception as exc:
            messagebox.showerror("Lỗi tạo Key", str(exc))
            return

        insert_license(
            db_path=self.db_path,
            serial_id=serial_id,
            customer_name=name,
            contact=self.var_contact.get().strip(),
            hwid=hwid_stored,
            license_key=key_str,
            expiry_date=exp_iso,
            expiry_label=exp_lbl,
            max_devices=max_dev,
            note=self.var_note.get().strip(),
        )
        self.var_out_key.set(key_str)
        self.var_status.set(f"✅ Đã tạo Key thành công cho '{name}' ({hwid_stored} | {exp_lbl}) và lưu vào Database SQLite.")
        self._reload_table()

    def _copy_text(self, text: str, ok_msg: str):
        if not text:
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.var_status.set(f"📋 {ok_msg}")

    def _copy_key(self):
        k = self.var_out_key.get().strip()
        if not k:
            messagebox.showinfo("Chưa có Key", "Hãy bấm 'TẠO KEY & LƯU DATABASE' trước.")
            return
        self._copy_text(k, "Đã copy mã Key vào bộ nhớ tạm!")

    def _copy_customer_msg(self):
        k = self.var_out_key.get().strip()
        if not k:
            messagebox.showinfo("Chưa có Key", "Hãy bấm 'TẠO KEY & LƯU DATABASE' trước.")
            return
        name = self.var_name.get().strip() or "Thầy/Cô"
        hwid = "Mọi máy" if self.var_open_key.get() else (normalize_hwid(self.var_hwid.get()) or self.var_hwid.get())
        exp = self.var_exp_preview.get().replace("Hạn dự kiến: ", "")
        msg = (
            f"Gửi {name} thông tin kích hoạt phần mềm Quản Lý Lớp Học:\n"
            f"• Mã máy: {hwid}\n"
            f"• Hạn sử dụng: {exp}\n"
            f"• Key kích hoạt:\n{k}\n\n"
            f"(Copy toàn bộ dòng Key bắt đầu bằng QLH1-... dán vào ô Kích hoạt khi mở app)"
        )
        self._copy_text(msg, "Đã copy tin nhắn đầy đủ (Mã máy + Key + Hạn dùng) sẵn sàng dán Zalo/Facebook!")

    def _export_qkey(self):
        k = self.var_out_key.get().strip()
        if not k:
            messagebox.showinfo("Chưa có Key", "Hãy bấm 'TẠO KEY & LƯU DATABASE' trước.")
            return
        safe_name = "".join(ch if ch.isalnum() else "_" for ch in (self.var_name.get().strip() or "License"))
        p = filedialog.asksaveasfilename(
            title="Lưu file Key (.qkey)",
            defaultextension=".qkey",
            initialfile=f"Key_{safe_name}.qkey",
            filetypes=[("License Key File", "*.qkey")],
        )
        if p:
            with open(p, "w", encoding="utf-8") as f:
                json.dump({"owner": self.var_name.get().strip(), "key": k}, f, ensure_ascii=False, indent=2)
            self.var_status.set(f"💾 Đã xuất file key tại: {p}")

    def _reload_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        rows = list_licenses(self.db_path, self.var_search.get())
        self._rows_cache = rows
        for r in rows:
            st_vn = "Đã thu hồi" if r["status"] == "revoked" else "Đang cấp phép"
            tag = "revoked" if r["status"] == "revoked" else "active"
            self.tree.insert(
                "",
                "end",
                iid=str(r["id"]),
                values=(
                    r["id"],
                    r["customer_name"],
                    r["contact"],
                    r["hwid"],
                    r["expiry_label"],
                    r["max_devices"],
                    st_vn,
                    r["created_at"],
                    r["note"],
                ),
                tags=(tag,),
            )

    def _selected_row(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Chưa chọn dòng", "Vui lòng chọn 1 dòng trong danh sách.")
            return None
        rid = int(sel[0])
        for r in self._rows_cache:
            if r["id"] == rid:
                return r
        return None

    def _copy_selected_key(self):
        r = self._selected_row()
        if r:
            self.var_out_key.set(r["license_key"])
            self._copy_text(r["license_key"], f"Đã copy Key của '{r['customer_name']}' (ID {r['id']}).")

    def _load_selected_to_form(self):
        r = self._selected_row()
        if not r:
            return
        self.var_name.set(r["customer_name"])
        self.var_contact.set(r["contact"])
        if "MỌI MÁY" in r["hwid"]:
            self.var_open_key.set(True)
            self.var_hwid.set("")
        else:
            self.var_open_key.set(False)
            self.var_hwid.set(r["hwid"])
        self._toggle_open_key()
        self.var_max_dev.set(r["max_devices"])
        self.var_note.set(r["note"])
        self.var_out_key.set(r["license_key"])
        self.var_status.set(f"🔄 Đã nạp thông tin của '{r['customer_name']}' lên khung tạo Key.")

    def _set_selected_status(self, status: str):
        r = self._selected_row()
        if r:
            set_license_status(self.db_path, r["id"], status)
            self._reload_table()
            self.var_status.set(f"Đã cập nhật trạng thái ID {r['id']} -> {status}.")

    def _delete_selected(self):
        r = self._selected_row()
        if r and messagebox.askyesno("Xác nhận xóa", f"Xóa bản ghi của '{r['customer_name']}' (ID {r['id']}) khỏi Database?"):
            delete_license(self.db_path, r["id"])
            self._reload_table()
            self.var_status.set(f"🗑 Đã xóa bản ghi ID {r['id']}.")

    def _export_excel(self):
        p = filedialog.asksaveasfilename(
            title="Xuất danh sách Key ra Excel",
            defaultextension=".xlsx",
            initialfile="Danh_Sach_Key_Ban_Quyen.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if p:
            cnt = export_licenses_excel(self.db_path, p)
            self.var_status.set(f"📊 Đã xuất {cnt} bản ghi ra Excel: {p}")


if __name__ == "__main__":
    app = KeyGenAdminApp()
    app.mainloop()
