# -*- coding: utf-8 -*-
"""
Offline HWID-bound cryptographic license verification for Quản Lý Lớp Học.
Contains ONLY the Ed25519 public key (verify-only); the private signing seed
lives exclusively in the author's separate KeyGen_Admin tool.
"""

from __future__ import annotations

import base64
import ctypes
from ctypes import wintypes
import datetime
import hashlib
import json
import os
import re
import struct
import winreg
from dataclasses import dataclass
from typing import Optional, Tuple

from core.ed25519 import verify_signature

# Verify-only Ed25519 public key (matches author's private signing seed)
ED25519_PUBLIC_KEY_HEX = "5a908c85322ae5f8658ba7274b2e0e134730ac430f98aa2c3e49f6a4373955f6"
_LICENSE_EPOCH = datetime.date(2025, 1, 1)
_PAYLOAD_FMT = ">2s8sHBI"
_PAYLOAD_LEN = struct.calcsize(_PAYLOAD_FMT)  # 17 bytes
_KEY_PREFIX = "QLH1-"
_OPEN_HWID_DIGEST = b"\x00" * 8
_REG_PATH = r"Software\QuanLyLopHoc\License"


@dataclass
class LicenseInfo:
    key: str
    hwid_bound: bool
    expiry_days: int  # 0 = lifetime
    expiry_date: Optional[datetime.date]
    max_devices: int
    serial_id: int

    @property
    def is_lifetime(self) -> bool:
        return self.expiry_days == 0

    @property
    def expiry_label(self) -> str:
        if self.is_lifetime or self.expiry_date is None:
            return "Vĩnh viễn"
        return self.expiry_date.strftime("%d/%m/%Y")


def _get_machine_guid() -> str:
    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography") as key:
            val, _ = winreg.QueryValueEx(key, "MachineGuid")
            if val:
                return str(val).strip()
    except OSError:
        pass
    return ""


def _get_system_drive_serial() -> str:
    try:
        sys_drive = os.environ.get("SystemDrive", "C:") + "\\"
        vol_serial = wintypes.DWORD(0)
        k32 = ctypes.windll.kernel32
        k32.GetVolumeInformationW.argtypes = [
            wintypes.LPCWSTR,
            wintypes.LPWSTR,
            wintypes.DWORD,
            ctypes.POINTER(wintypes.DWORD),
            ctypes.POINTER(wintypes.DWORD),
            ctypes.POINTER(wintypes.DWORD),
            wintypes.LPWSTR,
            wintypes.DWORD,
        ]
        k32.GetVolumeInformationW.restype = wintypes.BOOL
        ok = k32.GetVolumeInformationW(sys_drive, None, 0, ctypes.byref(vol_serial), None, None, None, 0)
        if ok:
            return f"{vol_serial.value:08X}"
    except Exception:
        pass
    return ""


def get_machine_hwid() -> str:
    """Return deterministic 16-char hardware fingerprint formatted as QLH-XXXX-XXXX-XXXX-XXXX."""
    guid = _get_machine_guid()
    serial = _get_system_drive_serial()
    cpu = os.environ.get("PROCESSOR_IDENTIFIER", "").strip()
    raw = f"QLH-HWID-V1|{guid}|{serial}|{cpu}".encode("utf-8", errors="ignore")
    digest = hashlib.sha256(raw).hexdigest().upper()[:16]
    return f"QLH-{digest[0:4]}-{digest[4:8]}-{digest[8:12]}-{digest[12:16]}"


def normalize_hwid(hwid: str) -> str:
    cleaned = re.sub(r"[^A-Z0-9]", "", (hwid or "").upper())
    if cleaned.startswith("QLH") and len(cleaned) == 19:
        cleaned = cleaned[3:]
    if len(cleaned) != 16:
        return ""
    return f"QLH-{cleaned[0:4]}-{cleaned[4:8]}-{cleaned[8:12]}-{cleaned[12:16]}"


def hwid_digest8(hwid: str) -> bytes:
    """8-byte binding digest of canonical HWID, or 8 zero bytes for open/unbound keys."""
    if not hwid or hwid.strip().upper() in ("ANY", "*", "ALL", "OPEN"):
        return _OPEN_HWID_DIGEST
    norm = normalize_hwid(hwid)
    if not norm:
        raise ValueError("Mã máy (HWID) không đúng định dạng (ví dụ: QLH-XXXX-XXXX-XXXX-XXXX).")
    return hashlib.sha256(norm.encode("utf-8")).digest()[:8]


def _b64u_decode_unpadded(token: str) -> bytes:
    pad = "=" * ((4 - len(token) % 4) % 4)
    return base64.urlsafe_b64decode(token + pad)


def extract_key_string(raw_text: str) -> str:
    """Accept plain key string or .qkey JSON content."""
    s = (raw_text or "").strip()
    if s.startswith("{"):
        try:
            obj = json.loads(s)
            if isinstance(obj, dict) and obj.get("key"):
                return str(obj["key"]).strip()
        except Exception:
            pass
    m = re.search(r"QLH1-[A-Za-z0-9_-]{60,200}", s)
    return m.group(0) if m else s


def _epoch_day(dt: Optional[datetime.date] = None) -> int:
    d = dt or datetime.date.today()
    return max(0, (d - _LICENSE_EPOCH).days)


def _get_last_seen_day() -> int:
    best = 0
    dat_path = get_license_file_path()
    if os.path.exists(dat_path):
        try:
            with open(dat_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            best = max(best, int(data.get("last_seen_day", 0)))
        except Exception:
            pass
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH) as key:
            val, _ = winreg.QueryValueEx(key, "LastSeenDay")
            best = max(best, int(val))
    except Exception:
        pass
    return best


def verify_license_key(
    key_str: str,
    current_hwid: Optional[str] = None,
    check_clock: bool = True,
) -> Tuple[bool, str, Optional[LicenseInfo]]:
    """Verify Ed25519 signature, HWID binding, expiration date, and clock rollback."""
    cleaned_key = extract_key_string(key_str)
    if not cleaned_key or not cleaned_key.startswith(_KEY_PREFIX):
        return False, "Mã Key không đúng định dạng (phải bắt đầu bằng 'QLH1-').", None

    body_b64 = cleaned_key[len(_KEY_PREFIX) :]
    try:
        raw = _b64u_decode_unpadded(body_b64)
    except Exception:
        return False, "Mã Key bị lỗi ký tự hoặc không đầy đủ.", None

    if len(raw) != _PAYLOAD_LEN + 64:
        return False, "Độ dài Key không hợp lệ.", None

    payload = raw[:_PAYLOAD_LEN]
    sig = raw[_PAYLOAD_LEN:]

    pk_bytes = bytes.fromhex(ED25519_PUBLIC_KEY_HEX)
    if not verify_signature(pk_bytes, payload, sig):
        return False, "Chữ ký bảo mật của Key không hợp lệ (Key giả mạo hoặc bị sửa đổi).", None

    magic, digest8, expiry_days, max_devices, serial_id = struct.unpack(_PAYLOAD_FMT, payload)
    if magic != b"Q1":
        return False, "Phiên bản Key không được hỗ trợ.", None

    machine_hwid = current_hwid or get_machine_hwid()
    is_bound = digest8 != _OPEN_HWID_DIGEST
    if is_bound:
        if digest8 != hwid_digest8(machine_hwid):
            return False, f"Key này được cấp cho máy khác, không khớp với Mã máy ({machine_hwid}).", None

    expiry_date: Optional[datetime.date] = None
    if expiry_days > 0:
        expiry_date = _LICENSE_EPOCH + datetime.timedelta(days=expiry_days)
        today = datetime.date.today()
        if check_clock:
            last_seen = _get_last_seen_day()
            today_day = _epoch_day(today)
            if last_seen > 0 and today_day + 1 < last_seen:
                return False, "Phát hiện đồng hồ hệ thống bị chỉnh lùi. Vui lòng đặt lại đúng ngày giờ Windows.", None
        if today > expiry_date:
            return False, f"Key kích hoạt đã hết hạn vào ngày {expiry_date:%d/%m/%Y}. Vui lòng liên hệ tác giả để gia hạn.", None

    info = LicenseInfo(
        key=cleaned_key,
        hwid_bound=is_bound,
        expiry_days=expiry_days,
        expiry_date=expiry_date,
        max_devices=max_devices,
        serial_id=serial_id,
    )
    return True, f"Bản quyền hợp lệ ({info.expiry_label}).", info


def get_license_file_path() -> str:
    local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(local_app, "QuanLyLopHoc", "license.dat")


def save_activated_license(key_str: str) -> Tuple[bool, str, Optional[LicenseInfo]]:
    """Verify and persist activated license to %LocalAppData%\\QuanLyLopHoc\\license.dat and HKCU registry."""
    ok, msg, info = verify_license_key(key_str)
    if not ok or info is None:
        return False, msg, None

    today_day = _epoch_day()
    prev_day = _get_last_seen_day()
    seen_day = max(today_day, prev_day)

    dat_path = get_license_file_path()
    os.makedirs(os.path.dirname(dat_path), exist_ok=True)
    record = {
        "key": info.key,
        "hwid": get_machine_hwid(),
        "activated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "last_seen_day": seen_day,
    }
    with open(dat_path, "w", encoding="utf-8") as f:
        json.dump(record, f, ensure_ascii=False, indent=2)

    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _REG_PATH) as reg:
            winreg.SetValueEx(reg, "Key", 0, winreg.REG_SZ, info.key)
            winreg.SetValueEx(reg, "LastSeenDay", 0, winreg.REG_DWORD, seen_day)
    except Exception:
        pass

    return True, msg, info


def check_saved_license() -> Tuple[bool, str, Optional[LicenseInfo]]:
    """Check local license storage (file + registry fallback) and advance monotonic seen day."""
    key_str = ""
    dat_path = get_license_file_path()
    if os.path.exists(dat_path):
        try:
            with open(dat_path, "r", encoding="utf-8") as f:
                key_str = str(json.load(f).get("key", "")).strip()
        except Exception:
            key_str = ""
    if not key_str:
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH) as reg:
                key_str = str(winreg.QueryValueEx(reg, "Key")[0]).strip()
        except Exception:
            key_str = ""

    if not key_str:
        return False, "Phần mềm chưa được kích hoạt bản quyền trên máy này.", None

    ok, msg, info = verify_license_key(key_str, check_clock=True)
    if not ok or info is None:
        return False, msg, None

    # Advance monotonic clock marker
    today_day = _epoch_day()
    if today_day > _get_last_seen_day():
        try:
            if os.path.exists(dat_path):
                with open(dat_path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                data["last_seen_day"] = today_day
                with open(dat_path, "w", encoding="utf-8") as f:
                    json.dump(data, f, ensure_ascii=False, indent=2)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _REG_PATH) as reg:
                winreg.SetValueEx(reg, "LastSeenDay", 0, winreg.REG_DWORD, today_day)
        except Exception:
            pass

    return True, msg, info
