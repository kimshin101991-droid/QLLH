# -*- coding: utf-8 -*-
"""Test Flask app routes and Week 3 generalization."""

import os
import sys

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from app import app
from tests.verify_output import verify_docx


def run_tests():
    client = app.test_client()

    r_home = client.get("/")
    assert r_home.status_code == 200
    assert "Auto Ghép Giáo Án Tuần Word" in r_home.get_data(as_text=True)
    print("[PASS] GET /")

    r_scan = client.get("/api/scan_week?week=3")
    assert r_scan.status_code == 200
    scan_data = r_scan.get_json()
    assert scan_data["template_exists"] is True
    assert scan_data["lbg_exists"] is True
    assert len(scan_data["subject_files"]) >= 5
    print(f"[PASS] GET /api/scan_week?week=3 -> {len(scan_data['subject_files'])} subject files")

    r_gen = client.post(
        "/api/generate_local",
        json={
            "week": 3,
            "normalize_headers": True,
            "include_appendix": True,
            "include_dao_duc": False,
            "fix_tkb": False,
            "save_to_documents": False,
        },
    )
    assert r_gen.status_code == 200, r_gen.get_data(as_text=True)
    gen_data = r_gen.get_json()
    print(
        f"[PASS] POST /api/generate_local (week=3): "
        f"inserted={gen_data['inserted_lessons']}, merged={gen_data['merged_slots']}, "
        f"placeholders={gen_data['placeholders']}, missing={gen_data['missing']}"
    )
    assert gen_data["missing"] == 0, f"Unexpected missing slots in week 3: {gen_data}"
    verify_docx(gen_data["output_path"])

    import docx
    WT = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"
    d3 = docx.Document(gen_data["output_path"])
    hdr3 = "".join((t.text or "") for t in d3.sections[0].header._element.findall(".//" + WT))
    assert "tuần 3" in hdr3.lower(), f"Expected 'tuần 3' in header, got: {hdr3!r}"
    print(f"[PASS] Week 3 page header updated cleanly: {hdr3.strip()}")

    r_dl = client.get(gen_data["download_url"])
    assert r_dl.status_code == 200
    assert len(r_dl.data) > 50000
    print(f"[PASS] GET {gen_data['download_url']} ({len(r_dl.data)} bytes)")


if __name__ == "__main__":
    run_tests()
