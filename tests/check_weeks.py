# -*- coding: utf-8 -*-
import os, sys
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, BASE_DIR)

from core.docx_merger import parse_lich_bao_giang, extract_lessons_from_docx, match_timetable_to_lessons
from tao_tuan_auto import DEFAULT_SUBJECTS_ROOT, find_subject_files_for_week

for w in [2, 3, 4, 5, 6, 7, 8, 9, 10]:
    lbg = rf"C:\Users\kimsh\Documents\TUAN {w} - 2026-2027.docx"
    if not os.path.exists(lbg):
        continue
    wt, yr, slots, _ = parse_lich_bao_giang(lbg)
    sfiles = find_subject_files_for_week(DEFAULT_SUBJECTS_ROOT, w)
    lbs = {}
    for sf in sfiles:
        ls, _ = extract_lessons_from_docx(sf)
        for lb in ls:
            lbs.setdefault(lb.subject, []).append(lb)
    ms = match_timetable_to_lessons(slots, lbs)
    warns = [m for m in ms if m.warning and m.action != "merged_prev"]
    miss = [m for m in ms if m.action == "missing"]
    print(f"=== TUAN {w}: slots={len(slots)} extracted={ {k: len(v) for k, v in lbs.items()} } missing={len(miss)} warns={len(warns)} ===")
    for m in miss:
        print(f"  [MISS] R{m.slot.row_index:02d} {m.slot.subject_raw} | {m.slot.lesson_raw[:60]} -> {m.warning}")
    for m in warns:
        mt = m.matched_lesson.title[:60] if m.matched_lesson else ""
        print(f"  [WARN] R{m.slot.row_index:02d} {m.slot.subject_raw} | {m.slot.lesson_raw[:50]} -> {mt}")
