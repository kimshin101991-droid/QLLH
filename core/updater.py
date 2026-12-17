# -*- coding: utf-8 -*-
"""
Software version metadata and Online + Offline (.exe) self-updater for Quản Lý Lớp Học.
Supports standard JSON manifest URLs, GitHub Releases API, and direct local .exe updates.
Uses only Python stdlib (zero extra dependencies).
"""

from __future__ import annotations

from dataclasses import dataclass
import datetime
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from typing import Callable, Optional, Tuple
import urllib.error
import urllib.request
import zipfile

APP_DISPLAY_NAME = "Quản Lý Lớp Học"
APP_VERSION = "2.0.3"
APP_RELEASE_DATE = "17/12/2026"
APP_AUTHOR = "Nguyễn Thanh"

APP_CHANGELOG = (
    "• Làm mới bảng thông báo cập nhật ngay khi mở ứng dụng, đồng bộ tiêu đề, phiên bản và ghi chú từ GitHub.\n"
    "• Tab 4 (Thông Tin): Bổ sung mã QR BIDV/VietQR nền trong suốt tiệp màu giao diện kèm nút Copy STK.\n"
    "• Cập nhật trực tiếp (Direct Update): Hỗ trợ tự cập nhật tại chỗ qua gói ZIP hoặc chạy ngầm, không cần cài lại.\n"
    "• Đầy đủ Tab 1 Lịch Báo Giảng, Tab 2 Giáo Án Tuần, Tab 3 Thư Mời & bản quyền Ed25519."
)

# Author can set a permanent hosted JSON manifest or GitHub Releases API URL here before building
DEFAULT_UPDATE_URL = "https://api.github.com/repos/kimshin101991-droid/QLLH/releases/latest"
_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)


@dataclass
class UpdateManifest:
    version: str
    release_date: str
    notes: str
    installer_url: str
    portable_url: str
    zip_url: str = ""
    sha256_installer: str = ""
    sha256_portable: str = ""
    sha256_zip: str = ""
    title: str = ""
    html_url: str = ""


def get_update_config_path() -> str:
    local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(local_app, "QuanLyLopHoc", "update_config.json")


def load_update_url() -> str:
    cfg_path = get_update_config_path()
    if os.path.exists(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                u = str(json.load(f).get("update_url", "")).strip()
            if u:
                return _normalize_manifest_url(u)
        except Exception:
            pass
    return DEFAULT_UPDATE_URL


def save_update_url(url: str) -> None:
    cfg_path = get_update_config_path()
    os.makedirs(os.path.dirname(cfg_path), exist_ok=True)
    norm = _normalize_manifest_url(url) if (url or "").strip() else ""
    with open(cfg_path, "w", encoding="utf-8") as f:
        json.dump({"update_url": norm}, f, ensure_ascii=False, indent=2)


def get_runtime_mode_label() -> str:
    if not getattr(sys, "frozen", False):
        return "Chế độ mã nguồn (Python)"
    exe_name = os.path.basename(sys.executable).lower()
    if "quanlylophoc" in exe_name:
        return "Bản cài đặt trên máy (QuanLyLopHoc.exe)"
    return f"Bản chạy trực tiếp ({os.path.basename(sys.executable)})"


def parse_semver(version_str: str) -> Tuple[int, ...]:
    nums = [int(x) for x in re.findall(r"\d+", version_str or "")]
    while len(nums) < 3:
        nums.append(0)
    return tuple(nums[:4])


def compare_versions(remote_v: str, local_v: str = APP_VERSION) -> int:
    """Return 1 if remote > local, 0 if equal, -1 if remote < local."""
    ra, la = parse_semver(remote_v), parse_semver(local_v)
    return 1 if ra > la else (-1 if ra < la else 0)


def is_newer_version(remote_v: str, local_v: str = APP_VERSION) -> bool:
    return compare_versions(remote_v, local_v) > 0


def _normalize_manifest_url(url: str) -> str:
    """Convert GitHub repo links (including .git or /releases) into GitHub Releases API URLs."""
    u = _normalize_download_url(url)
    m = re.match(
        r"^https?://github\.com/([^/]+)/([^/]+?)(?:\.git)?(?:/releases(?:/latest)?)?/?$",
        u,
        re.I,
    )
    if m:
        owner, repo = m.group(1), m.group(2)
        return f"https://api.github.com/repos/{owner}/{repo}/releases/latest"
    return u


def _normalize_download_url(url: str) -> str:
    """Convert share links like Google Drive view URLs into direct download URLs when needed."""
    u = (url or "").strip()
    m = re.search(r"drive\.google\.com/file/d/([^/]+)", u)
    if m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    return u


def _format_github_date(iso_str: str) -> str:
    """Convert GitHub UTC ISO-8601 timestamp into local Vietnamese dd/mm/yyyy HH:MM."""
    s = (iso_str or "").strip()
    if not s:
        return ""
    try:
        dt = datetime.datetime.fromisoformat(s.replace("Z", "+00:00"))
        local_dt = dt.astimezone()
        return local_dt.strftime("%d/%m/%Y %H:%M")
    except Exception:
        return s[:10]


def _parse_manifest_payload(data: dict) -> UpdateManifest:
    # 1. GitHub Releases API response
    if "tag_name" in data and "assets" in data:
        ver = str(data.get("tag_name", "")).lstrip("vV ").strip()
        pub = _format_github_date(str(data.get("published_at", "")))
        notes = str(data.get("body", "") or "").strip()
        title = str(data.get("name", "") or "").strip() or f"{APP_DISPLAY_NAME} v{ver}"
        html_url = str(data.get("html_url", "") or "").strip()
        inst_url = ""
        port_url = ""
        zip_url = ""
        for a in data.get("assets", []):
            name = str(a.get("name", "")).lower()
            dl = str(a.get("browser_download_url", ""))
            if name.endswith(".zip"):
                if "quanlylophoc" in name or "update" in name or not zip_url:
                    zip_url = dl
            elif name.endswith(".exe"):
                if "caidat" in name or "setup" in name:
                    inst_url = dl
                elif "autoghep" in name or "portable" in name or "quanlylophoc" in name:
                    port_url = dl
                elif not inst_url:
                    inst_url = dl
        return UpdateManifest(
            version=ver,
            release_date=pub,
            notes=notes,
            installer_url=inst_url,
            portable_url=port_url,
            zip_url=zip_url,
            title=title,
            html_url=html_url,
        )

    # 2. Standard custom version.json manifest
    ver = str(data.get("version", "")).lstrip("vV ").strip()
    return UpdateManifest(
        version=ver,
        release_date=str(data.get("release_date", "")).strip(),
        notes=str(data.get("notes", "") or data.get("changelog", "")).strip(),
        installer_url=_normalize_download_url(str(data.get("installer_url", "") or data.get("url", ""))),
        portable_url=_normalize_download_url(str(data.get("portable_url", ""))),
        zip_url=_normalize_download_url(str(data.get("zip_url", ""))),
        sha256_installer=str(data.get("sha256_installer", "") or data.get("sha256", "")).strip().lower(),
        sha256_portable=str(data.get("sha256_portable", "")).strip().lower(),
        sha256_zip=str(data.get("sha256_zip", "")).strip().lower(),
        title=str(data.get("title", "")).strip() or f"{APP_DISPLAY_NAME} v{ver}",
        html_url=str(data.get("html_url", "")).strip(),
    )


def check_for_updates(manifest_url: str, timeout: int = 12) -> UpdateManifest:
    """Fetch remote JSON manifest or GitHub Releases latest info."""
    url = _normalize_manifest_url(manifest_url)
    if not url or not re.match(r"^https?://", url, re.I):
        raise ValueError("Chưa có đường dẫn cập nhật (URL JSON hoặc GitHub API) hợp lệ.")

    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": f"QuanLyLopHoc/{APP_VERSION}",
            "Accept": "application/json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8-sig")
    except urllib.error.HTTPError as exc:
        if exc.code == 404 and "api.github.com/repos/" in url and "/releases/latest" in url:
            raise RuntimeError("Kho GitHub chưa có bản phát hành (Release) nào (HTTP 404).") from exc
        raise RuntimeError(f"Máy chủ phản hồi lỗi HTTP {exc.code}.") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Không kết nối được tới máy chủ cập nhật: {exc.reason}") from exc

    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise RuntimeError("Link cập nhật không trả về dữ liệu JSON hợp lệ.") from exc

    manifest = _parse_manifest_payload(data)
    if not manifest.version:
        raise RuntimeError("Dữ liệu cập nhật thiếu trường 'version'.")
    return manifest


def pick_download_target(manifest: UpdateManifest) -> Tuple[str, str, str]:
    """Return (url, sha256, filename) preferring direct in-place update packages for the running mode."""
    is_installed = getattr(sys, "frozen", False) and "quanlylophoc" in os.path.basename(sys.executable).lower()
    if is_installed:
        if manifest.zip_url:
            return manifest.zip_url, manifest.sha256_zip, "QuanLyLopHoc_Update.zip"
        if manifest.installer_url:
            return manifest.installer_url, manifest.sha256_installer, "CaiDat_QuanLyLopHoc_Update.exe"
        if manifest.portable_url:
            return manifest.portable_url, manifest.sha256_portable, "AutoGhepGiaoAnTuan_Update.exe"
    else:
        if manifest.portable_url:
            return manifest.portable_url, manifest.sha256_portable, "AutoGhepGiaoAnTuan_Update.exe"
        if manifest.zip_url:
            return manifest.zip_url, manifest.sha256_zip, "QuanLyLopHoc_Update.zip"
        if manifest.installer_url:
            return manifest.installer_url, manifest.sha256_installer, "CaiDat_QuanLyLopHoc_Update.exe"
    raise ValueError("Bản phát hành mới chưa đính kèm file cập nhật (.zip hoặc .exe) để tải về.")


def download_update_file(
    url: str,
    dest_path: str,
    progress_cb: Optional[Callable[[int, int], None]] = None,
    expected_sha256: str = "",
    timeout: int = 45,
) -> str:
    """Stream download an update .exe with optional progress callback and SHA-256 verification."""
    dl_url = _normalize_download_url(url)
    req = urllib.request.Request(dl_url, headers={"User-Agent": f"QuanLyLopHoc/{APP_VERSION}"})
    os.makedirs(os.path.dirname(os.path.abspath(dest_path)), exist_ok=True)
    h = hashlib.sha256()

    with urllib.request.urlopen(req, timeout=timeout) as resp, open(dest_path, "wb") as out_f:
        total = int(resp.headers.get("Content-Length") or 0)
        done = 0
        while True:
            chunk = resp.read(65536)
            if not chunk:
                break
            out_f.write(chunk)
            h.update(chunk)
            done += len(chunk)
            if progress_cb:
                progress_cb(done, total)

    if os.path.getsize(dest_path) < 1024:
        raise RuntimeError("File tải về quá nhỏ hoặc không phải gói cập nhật hợp lệ.")
    is_zip = dest_path.lower().endswith(".zip")
    with open(dest_path, "rb") as f:
        sig = f.read(2)
    if is_zip and sig != b"PK":
        raise RuntimeError("File tải về không đúng định dạng gói nén ZIP (.zip).")
    if not is_zip and sig != b"MZ":
        raise RuntimeError("File tải về không đúng định dạng thực thi Windows (.exe).")

    if expected_sha256:
        actual = h.hexdigest().lower()
        if actual != expected_sha256.lower():
            raise RuntimeError("Mã kiểm tra toàn vẹn SHA-256 không khớp. Đã hủy cập nhật để đảm bảo an toàn.")

    return dest_path


def _resolve_zip_payload_root(extract_dir: str) -> str:
    """Locate the directory inside the extracted update zip that holds QuanLyLopHoc.exe."""
    if os.path.exists(os.path.join(extract_dir, "QuanLyLopHoc.exe")):
        return extract_dir
    for name in os.listdir(extract_dir):
        cand = os.path.join(extract_dir, name)
        if os.path.isdir(cand) and os.path.exists(os.path.join(cand, "QuanLyLopHoc.exe")):
            return cand
    raise ValueError("Gói cập nhật .zip không chứa file QuanLyLopHoc.exe hợp lệ.")


def apply_zip_update(zip_path: str, install_dir: str = "") -> str:
    """
    Extract a release update ZIP into a staging folder and replace the installed
    QuanLyLopHoc folder directly in-place once the current process exits, then relaunch.
    """
    if not os.path.exists(zip_path):
        raise FileNotFoundError(f"Không tìm thấy gói cập nhật:\n{zip_path}")
    if not zipfile.is_zipfile(zip_path):
        raise ValueError("File được chọn không phải file nén .zip hợp lệ.")

    stage_root = tempfile.mkdtemp(prefix="qlh_zip_upd_")
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            zf.extractall(stage_root)
        payload_src = _resolve_zip_payload_root(stage_root)
    except Exception:
        shutil.rmtree(stage_root, ignore_errors=True)
        raise

    if install_dir:
        target_dir = os.path.abspath(install_dir)
    elif getattr(sys, "frozen", False) and "quanlylophoc" in os.path.basename(sys.executable).lower():
        target_dir = os.path.dirname(os.path.abspath(sys.executable))
    else:
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        target_dir = os.path.join(local_app, "Programs", "QuanLyLopHoc")

    os.makedirs(target_dir, exist_ok=True)
    target_exe = os.path.join(target_dir, "QuanLyLopHoc.exe")
    pid = os.getpid()

    bat_fd, bat_path = tempfile.mkstemp(prefix="qlh_zip_", suffix=".bat")
    with os.fdopen(bat_fd, "w", encoding="utf-8") as bf:
        bf.write("@echo off\n")
        bf.write("chcp 65001 >nul\n")
        bf.write(":waitloop\n")
        bf.write(f'tasklist /FI "PID eq {pid}" 2>nul | find "{pid}" >nul\n')
        bf.write("if not errorlevel 1 (\n")
        bf.write("  ping -n 2 127.0.0.1 >nul\n")
        bf.write("  goto waitloop\n")
        bf.write(")\n")
        bf.write("ping -n 2 127.0.0.1 >nul\n")
        bf.write(f'xcopy /E /Y /I /Q "{payload_src}\\*" "{target_dir}\\" >nul\n')
        bf.write(f'rmdir /S /Q "{stage_root}" >nul 2>&1\n')
        bf.write(f'start "" "{target_exe}"\n')
        bf.write(f'del /F /Q "{bat_path}" >nul 2>&1\n')

    subprocess.Popen(
        ["cmd.exe", "/c", bat_path],
        creationflags=_NO_WINDOW,
        close_fds=True,
    )
    return "direct_zip_scheduled"


def apply_exe_update(new_exe_path: str) -> str:
    """
    Apply a downloaded/chosen .zip or .exe update directly:
    - If .zip -> direct in-place folder update & auto-relaunch.
    - If CaiDat_*.exe & currently running installed QuanLyLopHoc -> silent in-place update without Setup Wizard.
    - If CaiDat_*.exe & not installed -> launch Setup Wizard.
    - If running frozen portable EXE -> self-replace & auto-relaunch.
    """
    if not os.path.exists(new_exe_path):
        raise FileNotFoundError(f"Không tìm thấy file cập nhật:\n{new_exe_path}")
    if new_exe_path.lower().endswith(".zip"):
        return apply_zip_update(new_exe_path)

    with open(new_exe_path, "rb") as f:
        if f.read(2) != b"MZ":
            raise ValueError("File được chọn không phải file thực thi Windows (.exe) hợp lệ.")

    base = os.path.basename(new_exe_path).lower()
    is_installed = getattr(sys, "frozen", False) and "quanlylophoc" in os.path.basename(sys.executable).lower()
    if "caidat" in base or "setup" in base:
        if is_installed:
            target_dir = os.path.dirname(os.path.abspath(sys.executable))
            subprocess.Popen(
                [new_exe_path, "--silent-update", target_dir, str(os.getpid())],
                cwd=os.path.dirname(os.path.abspath(new_exe_path)),
            )
            return "silent_installer_launched"
        subprocess.Popen([new_exe_path], cwd=os.path.dirname(os.path.abspath(new_exe_path)))
        return "installer_launched"

    if not getattr(sys, "frozen", False):
        subprocess.Popen([new_exe_path], cwd=os.path.dirname(os.path.abspath(new_exe_path)))
        return "launched_only"

    current_exe = os.path.abspath(sys.executable)
    pid = os.getpid()
    if os.path.abspath(new_exe_path).lower() == current_exe.lower():
        subprocess.Popen([current_exe], cwd=os.path.dirname(current_exe))
        return "launched_only"

    bat_fd, bat_path = tempfile.mkstemp(prefix="qlh_upd_", suffix=".bat")
    with os.fdopen(bat_fd, "w", encoding="utf-8") as bf:
        bf.write("@echo off\n")
        bf.write("chcp 65001 >nul\n")
        bf.write(":waitloop\n")
        bf.write(f'tasklist /FI "PID eq {pid}" 2>nul | find "{pid}" >nul\n')
        bf.write("if not errorlevel 1 (\n")
        bf.write("  ping -n 2 127.0.0.1 >nul\n")
        bf.write("  goto waitloop\n")
        bf.write(")\n")
        bf.write("ping -n 2 127.0.0.1 >nul\n")
        bf.write(f'copy /Y "{new_exe_path}" "{current_exe}" >nul\n')
        bf.write(f'start "" "{current_exe}"\n')
        bf.write(f'del /F /Q "{bat_path}" >nul 2>&1\n')

    subprocess.Popen(
        ["cmd.exe", "/c", bat_path],
        creationflags=_NO_WINDOW,
        close_fds=True,
    )
    return "self_replace_scheduled"
