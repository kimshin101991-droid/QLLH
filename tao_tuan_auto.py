# -*- coding: utf-8 -*-
"""
1-Click CLI / quick runner to assemble any week (e.g. Week 2) modeled after Week 1.
"""

import argparse
import glob
import os
import re
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.docx_merger import build_weekly_docx


DEFAULT_WEEK1 = r"C:\Users\kimsh\Documents\TUAN 1 - 2026-2027.docx"
DEFAULT_DOCS_DIR = r"C:\Users\kimsh\Documents"
_SUBJ_CANDIDATES = [
    r"C:\Users\kimsh\Documents\26.27 Giáo án word 4 HT",
    r"C:\Users\kimsh\Downloads\26.27 Giáo án word 4 HT",
]
DEFAULT_SUBJECTS_ROOT = next((p for p in _SUBJ_CANDIDATES if os.path.isdir(p)), _SUBJ_CANDIDATES[0])


def find_subject_files_for_week(root_dir: str, week_num: int):
    found = []
    pat = re.compile(rf"(?:tuần|tuan)\s*0?{week_num}(?:\D|$)", re.IGNORECASE)
    for root, _, files in os.walk(root_dir):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$") and pat.search(f):
                found.append(os.path.join(root, f))
    return sorted(found)


def main():
    parser = argparse.ArgumentParser(description="Tự động ghép giáo án tuần theo mẫu Tuần 1")
    parser.add_argument("--week", type=int, default=2, help="Số tuần cần ghép (mặc định: 2)")
    parser.add_argument("--template", default=DEFAULT_WEEK1, help="File Word Tuần 1 mẫu")
    parser.add_argument("--lbg", default="", help="File Word Lịch báo giảng tuần N")
    parser.add_argument("--subjects-dir", default=DEFAULT_SUBJECTS_ROOT, help="Thư mục chứa giáo án các môn")
    parser.add_argument("--out", default="", help="Đường dẫn file Word đầu ra")
    parser.add_argument("--include-dao-duc", action="store_true", help="Chèn Đạo đức kể cả khi TKB ghi GVBM")
    parser.add_argument("--fix-tkb", action="store_true", help="Tự động sửa tên bài lệch trên bảng Lịch báo giảng")
    args = parser.parse_args()

    lbg_path = args.lbg or os.path.join(DEFAULT_DOCS_DIR, f"TUAN {args.week} - 2026-2027.docx")
    out_path = args.out or os.path.join(BASE_DIR, "output", f"TUAN_{args.week}_2026-2027_AUTO.docx")
    subject_files = find_subject_files_for_week(args.subjects_dir, args.week)

    print(f"Mau Tuan 1 : {args.template}")
    print(f"LBG Tuan {args.week} : {lbg_path}")
    print(f"Cac mon tim thay ({len(subject_files)}):")
    for sf in subject_files:
        print(f"  - {sf}")

    res = build_weekly_docx(
        template_week1_path=args.template,
        lbg_week_path=lbg_path,
        subject_files=subject_files,
        output_path=out_path,
        include_dao_duc_even_if_gvbm=args.include_dao_duc,
        fix_timetable_mismatches=args.fix_tkb,
    )

    print("\n=== KET QUA GHEP ===")
    print(f"Tuan      : {res['week_title']}")
    print(f"File xuat : {res['output_path']}")
    print(
        f"Thong ke  : {res['inserted_lessons']} bai da chen | "
        f"{res['merged_slots']} tiet gop 2 tiet | "
        f"{res['placeholders']} GVBM/ISMART/BDDP | "
        f"{res['missing']} thieu"
    )
    print("\nChi tiet tung tiet (Thu 2 -> Thu 6):")
    for m in res["matches"]:
        warn = f" [! {m['warning']}]" if m["warning"] else ""
        print(
            f"  R{m['row']:02d} | {m['day']:16s} | {m['session']:5s} T{m['period']} | "
            f"{m['subject']:16s} | {m['action']:13s} | {m['matched_title'][:60]}{warn}"
        )


if __name__ == "__main__":
    main()
