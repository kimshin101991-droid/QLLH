# -*- coding: utf-8 -*-
"""Verify generated Word files have valid relationships, images, and structure."""

import os
import sys
import docx
from docx.oxml.ns import qn

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)


def verify_docx(path: str):
    d = docx.Document(path)
    blips = d.element.body.findall(f".//{qn('a:blip')}")
    embeds = [b.get(qn("r:embed")) for b in blips if b.get(qn("r:embed"))]
    missing_rels = [r for r in embeds if r not in d.part.rels]
    docprs = [x.get("id") for x in d.element.body.findall(f".//{qn('wp:docPr')}")]

    print(f"File: {path}")
    print(f"  Paragraphs     : {len(d.paragraphs)}")
    print(f"  Tables         : {len(d.tables)}")
    print(f"  Images (blips) : {len(blips)} (unique rels: {len(set(embeds))})")
    print(f"  Missing rels   : {len(missing_rels)}")
    print(f"  Unique docPrId : {len(set(docprs))} / {len(docprs)}")

    assert len(missing_rels) == 0, f"Found broken image rels: {missing_rels}"
    assert len(set(docprs)) == len(docprs), "Found duplicate wp:docPr id!"
    assert len(d.tables) >= 20, "Expected timetable + lesson tables + signature tables"
    print("  [PASS] Structure and image relationships are valid.")

    # Print section headers in order
    print("  Outline (Day & Subject headings):")
    for p in d.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        u = t.upper()
        if (
            u.startswith("TUẦN 0")
            or u.startswith("BUỔI ")
            or u in (
                "CHÀO CỜ - HOẠT ĐỘNG TRẢI NGHIỆM",
                "HOẠT ĐỘNG TRẢI NGHIỆM",
                "HOẠT ĐỘNG TRẢI NGHIỆM LỚP",
                "TIẾNG VIỆT",
                "TOÁN",
                "KHOA HỌC",
                "LỊCH SỬ VÀ ĐỊA LÍ",
                "ĐẠO ĐỨC",
                "ISMART",
                "ÂM NHẠC",
                "TIẾNG ANH",
                "TIN HỌC",
                "GDTC",
                "MĨ THUẬT",
                "CÔNG NGHỆ",
                "BỒI DƯỠNG – PHỤ ĐẠO",
                "PHỤ LỤC: PHIẾU HỌC TẬP",
            )
            or t.startswith("Bài ")
            or t.startswith("BÀI ")
            or t.startswith("TIẾT ")
            or t.startswith("(TIẾT ")
            or t.startswith("Tiết ")
            or "(GVBM)" in t
        ):
            print(f"    {t[:95]}")


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else os.path.join(BASE_DIR, "output", "TUAN_2_2026-2027_AUTO.docx")
    verify_docx(target)
