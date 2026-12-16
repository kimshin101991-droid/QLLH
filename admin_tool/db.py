# -*- coding: utf-8 -*-
"""
Local SQLite database manager for KeyGen_Admin (Author's License Registry).
Requires zero external DB server installation; stores records in license_admin.db.
"""

from __future__ import annotations

from contextlib import contextmanager
import datetime
import os
import sqlite3
from typing import Any, Dict, List

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill


def get_default_db_path(app_dir: str) -> str:
    candidate = os.path.join(app_dir, "license_admin.db")
    try:
        os.makedirs(app_dir, exist_ok=True)
        test_touch = os.path.join(app_dir, ".db_write_test")
        with open(test_touch, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(test_touch)
        return candidate
    except OSError:
        local_app = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
        fallback_dir = os.path.join(local_app, "QuanLyLopHoc_Admin")
        os.makedirs(fallback_dir, exist_ok=True)
        return os.path.join(fallback_dir, "license_admin.db")


@contextmanager
def _db_conn(db_path: str):
    conn = sqlite3.connect(db_path)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def init_db(db_path: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
    with _db_conn(db_path) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS licenses (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                serial_id INTEGER NOT NULL,
                customer_name TEXT NOT NULL,
                contact TEXT DEFAULT '',
                hwid TEXT NOT NULL,
                license_key TEXT NOT NULL,
                expiry_date TEXT DEFAULT '',
                expiry_label TEXT NOT NULL,
                max_devices INTEGER DEFAULT 1,
                status TEXT DEFAULT 'active',
                note TEXT DEFAULT '',
                created_at TEXT NOT NULL
            )
            """
        )


def insert_license(
    db_path: str,
    serial_id: int,
    customer_name: str,
    contact: str,
    hwid: str,
    license_key: str,
    expiry_date: str,
    expiry_label: str,
    max_devices: int,
    note: str = "",
) -> int:
    init_db(db_path)
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _db_conn(db_path) as conn:
        cur = conn.execute(
            """
            INSERT INTO licenses (
                serial_id, customer_name, contact, hwid, license_key,
                expiry_date, expiry_label, max_devices, status, note, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'active', ?, ?)
            """,
            (
                serial_id,
                customer_name.strip(),
                contact.strip(),
                hwid.strip(),
                license_key.strip(),
                expiry_date.strip(),
                expiry_label.strip(),
                int(max_devices),
                note.strip(),
                now_str,
            ),
        )
        return int(cur.lastrowid)


def list_licenses(db_path: str, search: str = "") -> List[Dict[str, Any]]:
    init_db(db_path)
    with _db_conn(db_path) as conn:
        conn.row_factory = sqlite3.Row
        q = (search or "").strip()
        if q:
            like = f"%{q}%"
            rows = conn.execute(
                """
                SELECT * FROM licenses
                WHERE customer_name LIKE ? OR contact LIKE ? OR hwid LIKE ? OR license_key LIKE ? OR note LIKE ?
                ORDER BY id DESC
                """,
                (like, like, like, like, like),
            ).fetchall()
        else:
            rows = conn.execute("SELECT * FROM licenses ORDER BY id DESC").fetchall()
        return [dict(r) for r in rows]


def set_license_status(db_path: str, row_id: int, status: str) -> None:
    init_db(db_path)
    with _db_conn(db_path) as conn:
        conn.execute("UPDATE licenses SET status = ? WHERE id = ?", (status, row_id))


def delete_license(db_path: str, row_id: int) -> None:
    init_db(db_path)
    with _db_conn(db_path) as conn:
        conn.execute("DELETE FROM licenses WHERE id = ?", (row_id,))


def export_licenses_excel(db_path: str, xlsx_path: str) -> int:
    rows = list_licenses(db_path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DanhSachKey"

    headers = ["STT", "ID", "Họ và tên", "Liên hệ (Zalo/SĐT)", "Mã máy (HWID)", "Hạn sử dụng", "Số máy", "Trạng thái", "Ngày cấp", "Key kích hoạt", "Ghi chú"]
    ws.append(headers)
    hdr_fill = PatternFill("solid", fgColor="1E3A8A")
    hdr_font = Font(bold=True, color="FFFFFF")
    for ci in range(1, len(headers) + 1):
        cell = ws.cell(1, ci)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for idx, r in enumerate(rows, 1):
        status_vn = "Đã thu hồi" if r["status"] == "revoked" else "Đang cấp phép"
        ws.append([
            idx,
            r["id"],
            r["customer_name"],
            r["contact"],
            r["hwid"],
            r["expiry_label"],
            r["max_devices"],
            status_vn,
            r["created_at"],
            r["license_key"],
            r["note"],
        ])

    widths = [6, 8, 24, 20, 26, 15, 9, 16, 20, 48, 24]
    for ci, w in enumerate(widths, 1):
        col_letter = openpyxl.utils.get_column_letter(ci)
        ws.column_dimensions[col_letter].width = w

    wb.save(xlsx_path)
    return len(rows)
