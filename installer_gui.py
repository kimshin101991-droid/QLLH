# -*- coding: utf-8 -*-
"""
1-File Windows Installer Wizard for Quản Lý Lớp Học.
Packages the prebuilt QuanLyLopHoc (--onedir) payload inside a single
Setup .exe (`CaiDat_QuanLyLopHoc.exe`), installs to %LocalAppData%\\Programs\\QuanLyLopHoc
(no UAC admin required), creates Desktop & Start Menu shortcuts, and registers
cleanly in Windows Apps & Features.
"""

import ctypes
from ctypes import wintypes
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import winreg

if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    BUNDLE_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    BUNDLE_DIR = APP_DIR

APP_NAME = "Quản Lý Lớp Học"
EXE_NAME = "QuanLyLopHoc.exe"
UNINSTALL_REG_PATH = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\QuanLyLopHoc"
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

try:
    from core.updater import APP_VERSION
except Exception:
    APP_VERSION = "2.0.0"


def get_default_install_dir() -> str:
    local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(local_app, "Programs", "QuanLyLopHoc")


def get_payload_dir() -> str:
    candidates = [
        os.path.join(BUNDLE_DIR, "app_payload"),
        os.path.join(APP_DIR, "dist", "QuanLyLopHoc"),
        os.path.join(APP_DIR, "app_payload"),
    ]
    for c in candidates:
        if os.path.isdir(c) and os.path.exists(os.path.join(c, EXE_NAME)):
            return c
    return ""


_KNOWN_FOLDER_GUIDS = {
    "Desktop": "{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}",
    "Programs": "{A77F5D77-2E2B-44C3-A6A2-ABA601054A51}",
}


class _GUID(ctypes.Structure):
    _fields_ = [
        ("Data1", wintypes.DWORD),
        ("Data2", wintypes.WORD),
        ("Data3", wintypes.WORD),
        ("Data4", ctypes.c_ubyte * 8),
    ]


def _guid_from_str(guid_str: str) -> _GUID:
    ole32 = ctypes.windll.ole32
    ole32.CLSIDFromString.argtypes = [wintypes.LPCWSTR, ctypes.POINTER(_GUID)]
    ole32.CLSIDFromString.restype = ctypes.c_long
    g = _GUID()
    hr = ole32.CLSIDFromString(guid_str, ctypes.byref(g))
    if hr < 0:
        raise ctypes.WinError(hr)
    return g


def _vtbl_call(ptr: ctypes.c_void_p, idx: int, restype, *argtypes):
    vtbl = ctypes.cast(ptr, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
    fn = ctypes.WINFUNCTYPE(restype, ctypes.c_void_p, *argtypes)(vtbl[idx])
    return lambda *args: fn(ptr, *args)


def _check_hr(hr: int):
    if hr < 0:
        raise ctypes.WinError(hr)


def _create_shortcut(lnk_path: str, target_path: str, work_dir: str, icon_path: str, description: str):
    """Create a Windows .lnk shortcut via IShellLinkW + IPersistFile (full UTF-16 Unicode), with UTF-16 VBS fallback."""
    os.makedirs(os.path.dirname(lnk_path), exist_ok=True)
    com_err = None
    ole32 = ctypes.windll.ole32
    ole32.CoInitializeEx.argtypes = [ctypes.c_void_p, wintypes.DWORD]
    ole32.CoInitializeEx.restype = ctypes.c_long
    ole32.CoCreateInstance.argtypes = [
        ctypes.POINTER(_GUID),
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_GUID),
        ctypes.POINTER(ctypes.c_void_p),
    ]
    ole32.CoCreateInstance.restype = ctypes.c_long

    hr_init = ole32.CoInitializeEx(None, 0x2)  # COINIT_APARTMENTTHREADED
    coinit_ok = hr_init in (0, 1)  # S_OK or S_FALSE
    sl = ctypes.c_void_p()
    pf = ctypes.c_void_p()
    try:
        clsid_sl = _guid_from_str("{00021401-0000-0000-C000-000000000046}")
        iid_slw = _guid_from_str("{000214F9-0000-0000-C000-000000000046}")
        iid_pf = _guid_from_str("{0000010b-0000-0000-C000-000000000046}")

        _check_hr(ole32.CoCreateInstance(ctypes.byref(clsid_sl), None, 1, ctypes.byref(iid_slw), ctypes.byref(sl)))
        _check_hr(_vtbl_call(sl, 20, ctypes.c_long, wintypes.LPCWSTR)(target_path))  # SetPath
        _check_hr(_vtbl_call(sl, 9, ctypes.c_long, wintypes.LPCWSTR)(work_dir))  # SetWorkingDirectory
        _check_hr(_vtbl_call(sl, 17, ctypes.c_long, wintypes.LPCWSTR, ctypes.c_int)(icon_path, 0))  # SetIconLocation
        _check_hr(_vtbl_call(sl, 7, ctypes.c_long, wintypes.LPCWSTR)(description))  # SetDescription
        _check_hr(
            _vtbl_call(sl, 0, ctypes.c_long, ctypes.POINTER(_GUID), ctypes.POINTER(ctypes.c_void_p))(
                ctypes.byref(iid_pf), ctypes.byref(pf)
            )
        )  # QueryInterface
        _check_hr(_vtbl_call(pf, 6, ctypes.c_long, wintypes.LPCWSTR, wintypes.BOOL)(lnk_path, True))  # Save
        return
    except Exception as exc:
        com_err = exc
    finally:
        if pf:
            _vtbl_call(pf, 2, wintypes.ULONG)()  # Release
        if sl:
            _vtbl_call(sl, 2, wintypes.ULONG)()  # Release
        if coinit_ok:
            ole32.CoUninitialize()

    # Fallback: UTF-16LE VBScript via cscript.exe (handles Unicode paths regardless of system codepage)
    def _vbs_esc(s: str) -> str:
        return s.replace('"', '""')

    vbs_code = (
        'Set ws = CreateObject("WScript.Shell")\r\n'
        f'Set sc = ws.CreateShortcut("{_vbs_esc(lnk_path)}")\r\n'
        f'sc.TargetPath = "{_vbs_esc(target_path)}"\r\n'
        f'sc.WorkingDirectory = "{_vbs_esc(work_dir)}"\r\n'
        f'sc.IconLocation = "{_vbs_esc(icon_path)},0"\r\n'
        f'sc.Description = "{_vbs_esc(description)}"\r\n'
        'sc.Save\r\n'
    )
    vbs_path = None
    try:
        fd, vbs_path = tempfile.mkstemp(suffix=".vbs")
        with os.fdopen(fd, "wb") as vf:
            vf.write(vbs_code.encode("utf-16"))
        res = subprocess.run(
            ["cscript.exe", "//NoLogo", "//B", vbs_path],
            capture_output=True,
            creationflags=_NO_WINDOW,
        )
        if res.returncode != 0:
            raise RuntimeError(f"COM error: {com_err}; VBS exit {res.returncode}")
    finally:
        if vbs_path and os.path.exists(vbs_path):
            try:
                os.remove(vbs_path)
            except OSError:
                pass


def _refresh_shell_icons(paths=None):
    """Notify Windows Explorer to reload .exe and .lnk icons immediately."""
    try:
        shell32 = ctypes.windll.shell32
        shell32.SHChangeNotify.argtypes = [ctypes.c_long, ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p]
        if paths:
            for p in paths:
                if p and os.path.exists(p):
                    shell32.SHChangeNotify(0x00002000, 0x0005, ctypes.c_wchar_p(p), None)  # SHCNE_UPDATEITEM | SHCNF_PATHW
        shell32.SHChangeNotify(0x08000000, 0x0000, None, None)  # SHCNE_ASSOCCHANGED
    except Exception:
        pass
    try:
        ie4 = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "ie4uinit.exe")
        if os.path.exists(ie4):
            subprocess.run([ie4, "-show"], capture_output=True, creationflags=_NO_WINDOW, timeout=5)
    except Exception:
        pass


def _get_special_folder(name: str) -> str:
    guid_str = _KNOWN_FOLDER_GUIDS.get(name)
    if not guid_str:
        return ""
    ole32 = ctypes.windll.ole32
    shell32 = ctypes.windll.shell32
    ole32.CoTaskMemFree.argtypes = [ctypes.c_void_p]
    shell32.SHGetKnownFolderPath.argtypes = [
        ctypes.POINTER(_GUID),
        wintypes.DWORD,
        wintypes.HANDLE,
        ctypes.POINTER(ctypes.c_wchar_p),
    ]
    shell32.SHGetKnownFolderPath.restype = ctypes.c_long
    folder_guid = _guid_from_str(guid_str)
    path_ptr = ctypes.c_wchar_p()
    hr = shell32.SHGetKnownFolderPath(ctypes.byref(folder_guid), 0, None, ctypes.byref(path_ptr))
    if hr < 0:
        return ""
    try:
        return path_ptr.value or ""
    finally:
        ole32.CoTaskMemFree(path_ptr)


class InstallerApp(tk.Tk):
    def __init__(self):
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("NguyenThanh.QuanLyLopHoc.Setup.1")
        except Exception:
            pass
        super().__init__()
        self.title(f"Cài đặt - {APP_NAME}")
        self.geometry("690x485")
        self.resizable(False, False)
        self.configure(bg="#efe6d2")
        self._hicon_small = None
        self._hicon_big = None

        self.var_dir = tk.StringVar(value=get_default_install_dir())
        self.var_desktop = tk.BooleanVar(value=True)
        self.var_startmenu = tk.BooleanVar(value=True)
        self.var_launch = tk.BooleanVar(value=True)
        self.var_status = tk.StringVar(value="Sẵn sàng cài đặt vào máy tính của bạn.")

        self._setup_styles()
        self._build_ui()
        self.update_idletasks()
        self._apply_icons()
        self.after(40, self._apply_icons)

    def _apply_icons(self):
        png_path = os.path.join(BUNDLE_DIR, "assets", "app_icon.png")
        ico_path = os.path.join(BUNDLE_DIR, "assets", "app_icon.ico")
        if os.path.exists(png_path):
            try:
                self._icon_img = tk.PhotoImage(file=png_path)
                self.iconphoto(True, self._icon_img)
            except Exception:
                pass
        if os.path.exists(ico_path):
            try:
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
                top = u32.GetAncestor(self.winfo_id(), 2) or self.winfo_id()
                if not self._hicon_small:
                    self._hicon_small = u32.LoadImageW(None, ico_path, 1, 16, 16, 0x0010)
                if not self._hicon_big:
                    self._hicon_big = u32.LoadImageW(None, ico_path, 1, 64, 64, 0x0010)
                if self._hicon_small:
                    u32.SendMessageW(top, 0x0080, 0, self._hicon_small)
                if self._hicon_big:
                    u32.SendMessageW(top, 0x0080, 1, self._hicon_big)
            except Exception:
                pass

    def _setup_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#fffdf7")
        style.configure("TCheckbutton", background="#fffdf7", font=("Segoe UI", 10), foreground="#2c2419")
        style.configure("TProgressbar", troughcolor="#efe6d2", background="#1d72e8", thickness=14)
        style.configure("Pri.TButton", font=("Segoe UI", 10, "bold"), padding=(18, 9), background="#1d72e8", foreground="#ffffff")
        style.map("Pri.TButton", background=[("active", "#155ec2"), ("disabled", "#cbd5e1")])
        style.configure("Sec.TButton", font=("Segoe UI", 9, "bold"), padding=(12, 6), background="#f5eede", foreground="#3d3222")
        style.map("Sec.TButton", background=[("active", "#ebe0c8")])

    def _build_ui(self):
        outer = tk.Frame(self, bg="#efe6d2", padx=16, pady=16)
        outer.pack(fill="both", expand=True)

        card = tk.Frame(outer, bg="#fffdf7", highlightbackground="#d8cbb0", highlightthickness=1, padx=20, pady=18)
        card.pack(fill="both", expand=True)

        # Header
        hdr = tk.Frame(card, bg="#fffdf7")
        hdr.pack(fill="x", pady=(0, 10))
        inst_logo_p = os.path.join(BUNDLE_DIR, "assets", "installer_logo.png")
        logo_p = inst_logo_p if os.path.exists(inst_logo_p) else os.path.join(BUNDLE_DIR, "assets", "app_icon.png")
        if os.path.exists(logo_p):
            img = tk.PhotoImage(file=logo_p)
            self._logo = img if logo_p == inst_logo_p else img.subsample(6, 6)
            tk.Label(hdr, image=self._logo, bg="#fffdf7").pack(side="left", padx=(0, 14))
        title_box = tk.Frame(hdr, bg="#fffdf7")
        title_box.pack(side="left", fill="x", expand=True)
        tk.Label(
            title_box,
            text="CÀI ĐẶT QUẢN LÝ LỚP HỌC",
            bg="#fffdf7",
            fg="#2c2419",
            font=("Segoe UI", 14, "bold"),
            anchor="w",
        ).pack(fill="x")
        tk.Label(
            title_box,
            text="Tác giả: Nguyễn Thanh  •  Bộ công cụ Làm Lịch Báo Giảng & Làm Thư Mời tự động",
            bg="#fffdf7",
            fg="#6b5e4b",
            font=("Segoe UI", 9),
            anchor="w",
        ).pack(fill="x")

        tk.Frame(card, bg="#e2d7c1", height=1).pack(fill="x", pady=(4, 12))

        # Summary box
        info = tk.Frame(card, bg="#f5eede", highlightbackground="#d8cbb0", highlightthickness=1, padx=12, pady=10)
        info.pack(fill="x", pady=(0, 12))
        tk.Label(
            info,
            text=(
                "Trình cài đặt sẽ sao chép ứng dụng vào máy tính để khởi chạy nhanh (không cần giải nén lại),\n"
                "tạo lối tắt mở bằng 1 cú nhấp chuột và hỗ trợ gỡ cài đặt gọn gàng trong Windows."
            ),
            bg="#f5eede",
            fg="#3d3222",
            font=("Segoe UI", 9),
            justify="left",
            anchor="w",
        ).pack(fill="x")

        # Install path
        tk.Label(card, text="Thư mục cài đặt:", bg="#fffdf7", fg="#2c2419", font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x")
        path_row = tk.Frame(card, bg="#fffdf7")
        path_row.pack(fill="x", pady=(4, 10))
        ttk.Entry(path_row, textvariable=self.var_dir, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True)
        ttk.Button(path_row, text="Chọn thư mục...", style="Sec.TButton", command=self.browse_dir).pack(side="left", padx=(8, 0))

        # Options
        ttk.Checkbutton(card, text="Tạo biểu tượng (Shortcut) ngoài màn hình Desktop", variable=self.var_desktop).pack(anchor="w", pady=2)
        ttk.Checkbutton(card, text="Tạo lối tắt trong Start Menu Windows", variable=self.var_startmenu).pack(anchor="w", pady=2)
        ttk.Checkbutton(card, text="Mở ứng dụng Quản Lý Lớp Học ngay sau khi cài đặt", variable=self.var_launch).pack(anchor="w", pady=2)

        # Progress & status
        self.prog = ttk.Progressbar(card, mode="determinate", maximum=100, value=0)
        self.prog.pack(fill="x", pady=(14, 6))
        tk.Label(card, textvariable=self.var_status, bg="#fffdf7", fg="#166534", font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x")

        # Action buttons
        btns = tk.Frame(card, bg="#fffdf7")
        btns.pack(fill="x", pady=(14, 0))
        self.btn_install = ttk.Button(btns, text="⚡ CÀI ĐẶT NGAY", style="Pri.TButton", command=self.start_install)
        self.btn_install.pack(side="left")
        self.btn_cancel = ttk.Button(btns, text="Đóng", style="Sec.TButton", command=self.destroy)
        self.btn_cancel.pack(side="right")

    def browse_dir(self):
        d = filedialog.askdirectory(title="Chọn thư mục cài đặt Quản Lý Lớp Học")
        if d:
            if not d.rstrip("\\/").lower().endswith("quanlylophoc"):
                d = os.path.join(d, "QuanLyLopHoc")
            self.var_dir.set(d)

    def start_install(self):
        payload = get_payload_dir()
        if not payload:
            messagebox.showerror("Thiếu dữ liệu", "Không tìm thấy gói ứng dụng để cài đặt.")
            return
        dest = self.var_dir.get().strip()
        if not dest:
            messagebox.showerror("Thiếu đường dẫn", "Vui lòng chọn thư mục cài đặt.")
            return

        self.btn_install.config(state="disabled")
        self.btn_cancel.config(state="disabled")
        mk_desk = self.var_desktop.get()
        mk_sm = self.var_startmenu.get()
        auto_open = self.var_launch.get()

        def worker():
            try:
                self._set_progress(10, "Đang dừng phiên bản cũ (nếu đang mở)...")
                subprocess.run(["taskkill", "/F", "/IM", EXE_NAME], capture_output=True, creationflags=_NO_WINDOW)
                time.sleep(0.4)

                self._set_progress(25, f"Đang cài đặt vào {dest}...")
                if os.path.exists(dest):
                    shutil.rmtree(dest, ignore_errors=True)
                shutil.copytree(payload, dest, dirs_exist_ok=True)
                exe_path = os.path.join(dest, EXE_NAME)
                if not os.path.exists(exe_path):
                    raise FileNotFoundError(f"Không tìm thấy {EXE_NAME} sau khi sao chép.")

                bundled_ico = os.path.join(BUNDLE_DIR, "assets", "app_icon.ico")
                dest_ico = os.path.join(dest, "app_icon.ico")
                icon_target = exe_path
                if os.path.exists(bundled_ico):
                    try:
                        shutil.copy2(bundled_ico, dest_ico)
                        icon_target = dest_ico
                    except OSError:
                        pass

                self._set_progress(65, "Đang tạo trình gỡ cài đặt...")
                uninst_bat = os.path.join(dest, "Uninstall.bat")
                desktop_dir = _get_special_folder("Desktop") or os.path.join(os.path.expanduser("~"), "Desktop")
                sm_programs = _get_special_folder("Programs") or os.path.join(
                    os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs"
                )
                sm_folder = os.path.join(sm_programs, APP_NAME)
                desk_lnk = os.path.join(desktop_dir, f"{APP_NAME}.lnk")
                sm_lnk = os.path.join(sm_folder, f"{APP_NAME}.lnk")

                with open(uninst_bat, "w", encoding="utf-8") as f:
                    f.write("@echo off\n")
                    f.write("chcp 65001 >nul\n")
                    f.write(f'taskkill /F /IM "{EXE_NAME}" >nul 2>&1\n')
                    f.write(f'del /F /Q "{desk_lnk}" >nul 2>&1\n')
                    f.write(f'rmdir /S /Q "{sm_folder}" >nul 2>&1\n')
                    f.write(f'reg delete "HKCU\\{UNINSTALL_REG_PATH}" /f >nul 2>&1\n')
                    f.write('cd /d "%TEMP%"\n')
                    f.write(f'start "" /b cmd /c "ping -n 2 127.0.0.1 >nul & rmdir /S /Q "{dest}""\n')

                self._set_progress(78, "Đang tạo lối tắt (Shortcuts)...")
                shortcut_warnings = []
                created_lnks = []
                if mk_desk and os.path.isdir(desktop_dir):
                    try:
                        _create_shortcut(desk_lnk, exe_path, dest, icon_target, APP_NAME)
                        created_lnks.append(desk_lnk)
                    except Exception as exc:
                        shortcut_warnings.append(f"Desktop shortcut: {exc}")
                if mk_sm:
                    try:
                        _create_shortcut(sm_lnk, exe_path, dest, icon_target, APP_NAME)
                        created_lnks.append(sm_lnk)
                        uninst_lnk = os.path.join(sm_folder, f"Gỡ cài đặt {APP_NAME}.lnk")
                        _create_shortcut(uninst_lnk, uninst_bat, dest, icon_target, f"Gỡ cài đặt {APP_NAME}")
                        created_lnks.append(uninst_lnk)
                    except Exception as exc:
                        shortcut_warnings.append(f"Start Menu shortcut: {exc}")

                self._set_progress(90, "Đang đăng ký với Windows...")
                with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_PATH) as key:
                    winreg.SetValueEx(key, "DisplayName", 0, winreg.REG_SZ, APP_NAME)
                    winreg.SetValueEx(key, "Publisher", 0, winreg.REG_SZ, "Nguyễn Thanh")
                    winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, APP_VERSION)
                    winreg.SetValueEx(key, "DisplayIcon", 0, winreg.REG_SZ, icon_target)
                    winreg.SetValueEx(key, "InstallLocation", 0, winreg.REG_SZ, dest)
                    winreg.SetValueEx(key, "UninstallString", 0, winreg.REG_SZ, f'cmd /c "{uninst_bat}"')
                    winreg.SetValueEx(key, "NoModify", 0, winreg.REG_DWORD, 1)
                    winreg.SetValueEx(key, "NoRepair", 0, winreg.REG_DWORD, 1)

                _refresh_shell_icons([exe_path, icon_target] + created_lnks)

                self._set_progress(100, "✅ Cài đặt hoàn tất!")
                self.after(0, lambda w=shortcut_warnings: self._on_done(exe_path, dest, auto_open, w))
            except Exception as exc:
                self.after(0, lambda e=str(exc): self._on_err(e))

        threading.Thread(target=worker, daemon=True).start()

    def _set_progress(self, val: int, msg: str):
        self.after(0, lambda: (self.prog.configure(value=val), self.var_status.set(msg)))

    def _on_done(self, exe_path: str, dest: str, auto_open: bool, warnings: list = None):
        self.btn_cancel.config(state="normal")
        msg = f"Đã cài đặt xong '{APP_NAME}' tại:\n{dest}\n\nBạn có thể mở app từ biểu tượng ngoài màn hình Desktop hoặc Start Menu."
        if warnings:
            msg += "\n\nLưu ý nhỏ:\n- " + "\n- ".join(warnings)
        messagebox.showinfo("Cài đặt thành công!", msg)
        if auto_open and os.path.exists(exe_path):
            subprocess.Popen([exe_path], cwd=dest)
        self.destroy()

    def _on_err(self, err: str):
        self.btn_install.config(state="normal")
        self.btn_cancel.config(state="normal")
        self.var_status.set(f"❌ Lỗi cài đặt: {err}")
        messagebox.showerror("Lỗi cài đặt", err)


def run_silent_update(target_dir: str, old_pid: int = 0):
    """Replace an existing installed QuanLyLopHoc folder directly without showing the Setup Wizard."""
    payload = get_payload_dir()
    if not payload:
        raise RuntimeError("Không tìm thấy dữ liệu ứng dụng trong gói cập nhật.")
    dest = os.path.abspath(target_dir or get_default_install_dir())

    if old_pid > 0:
        for _ in range(30):
            chk = subprocess.run(
                ["tasklist", "/FI", f"PID eq {old_pid}"],
                capture_output=True,
                text=True,
                creationflags=_NO_WINDOW,
            )
            if str(old_pid) not in (chk.stdout or ""):
                break
            time.sleep(0.3)

    subprocess.run(["taskkill", "/F", "/IM", EXE_NAME], capture_output=True, creationflags=_NO_WINDOW)
    time.sleep(0.5)

    os.makedirs(dest, exist_ok=True)
    shutil.copytree(payload, dest, dirs_exist_ok=True)
    exe_path = os.path.join(dest, EXE_NAME)
    if not os.path.exists(exe_path):
        raise FileNotFoundError(f"Không tìm thấy {EXE_NAME} sau khi cập nhật.")

    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, UNINSTALL_REG_PATH, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, "DisplayVersion", 0, winreg.REG_SZ, APP_VERSION)
    except OSError:
        pass

    subprocess.Popen([exe_path], cwd=dest)


if __name__ == "__main__":
    if len(sys.argv) >= 2 and sys.argv[1] == "--silent-update":
        tgt = sys.argv[2] if len(sys.argv) >= 3 else get_default_install_dir()
        pid_val = int(sys.argv[3]) if len(sys.argv) >= 4 and sys.argv[3].isdigit() else 0
        try:
            run_silent_update(tgt, pid_val)
        except Exception as exc:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Lỗi cập nhật trực tiếp", str(exc))
            root.destroy()
            sys.exit(1)
        sys.exit(0)
    app = InstallerApp()
    app.mainloop()
