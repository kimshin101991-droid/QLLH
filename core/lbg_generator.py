# -*- coding: utf-8 -*-
"""
Core engine for generating weekly Lịch Báo Giảng (.docx) documents
following the 36-row school Lịch Báo Giảng template and KHDH / PPCT data.
"""

from __future__ import annotations

import datetime
import os
import re
import threading
from dataclasses import dataclass, replace
from typing import Dict, List, Optional, Tuple

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

from core.docx_merger import (
    apply_font_to_docx,
    canonical_subject,
    extract_lessons_from_docx,
    norm_key,
)


def _find_week_docx_files(root_dir: str, week: int) -> List[str]:
    if not root_dir or not os.path.isdir(root_dir):
        return []
    pat = re.compile(rf"(?:tuần|tuan)\s*0?{week}(?:\D|$)", re.IGNORECASE)
    found: List[str] = []
    for root, _, files in os.walk(root_dir):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$") and pat.search(f):
                found.append(os.path.join(root, f))
    return sorted(found)


# Academic year 2026-2027 baseline: Tuần 1 starts Monday 31/08/2026
DEFAULT_WEEK1_MONDAY = datetime.date(2026, 8, 31)
DAY_LABELS = ["Hai", "Ba", "TƯ", "NĂM", "SÁU"]

SPECIALIST_SUBJECTS = {
    "Tiếng Anh",
    "Âm nhạc",
    "Mĩ thuật",
    "Tin học",
    "GDTC",
}


@dataclass
class LbgSlotRow:
    row_index: int
    day_index: int  # 0..4 (Mon..Fri)
    day_label: str  # e.g. "Hai\n28/12"
    session: str    # "Sáng" | "Chiều"
    period: str     # "1".."7"
    subject: str    # "Tiếng Việt", "Toán", ...
    lesson: str     # TÊN BÀI GIẢNG
    note: str       # Ghi chú
    source_tag: str = ""


def suggest_week_dates(week: int, base_monday: datetime.date = DEFAULT_WEEK1_MONDAY) -> Tuple[datetime.date, datetime.date]:
    """Return (Monday, Friday) for 1-based teaching week."""
    w = max(1, int(week))
    mon = base_monday + datetime.timedelta(days=7 * (w - 1))
    fri = mon + datetime.timedelta(days=4)
    return mon, fri


def _fmt_short_dm(dt: datetime.date) -> str:
    return f"{dt.day:02d}/{dt.month:02d}"


def _fmt_full_dmy(dt: datetime.date) -> str:
    return f"{dt.day:02d}/{dt.month:02d}/{dt.year}"


def _clean_text(s: str) -> str:
    if not s:
        return ""
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in s.splitlines()]
    lines = [ln for ln in lines if ln]
    return "\n".join(lines)


def _clean_single_line(s: str) -> str:
    return re.sub(r"\s+", " ", s or "").strip()


def _detect_khdh_table_subjects(doc: docx.Document) -> Dict[int, str]:
    """Map each table index in a KHDH .docx to its canonical subject name."""
    # Map preceding paragraph text -> table index via document body child order
    body = doc.element.body
    tbl_elements = [t._tbl for t in doc.tables]
    last_heading = ""
    table_map: Dict[int, str] = {}

    for child in body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            txt = "".join(child.itertext()).strip()
            if txt and re.match(r"^\d+\.\s*MÔN\s+", txt, re.I):
                last_heading = txt
        elif tag == "tbl":
            try:
                ti = tbl_elements.index(child)
            except ValueError:
                continue
            subj = _subject_from_heading_or_table(last_heading, doc.tables[ti])
            if subj:
                table_map[ti] = subj
            last_heading = ""

    return table_map


def _subject_from_heading_or_table(heading: str, tbl) -> str:
    k = norm_key(heading)
    if "tieng viet" in k:
        return "Tiếng Việt"
    if "toan" in k:
        return "Toán"
    if "khoa hoc" in k:
        return "Khoa học"
    if "dao duc" in k:
        return "Đạo đức"
    if "trai nghiem" in k or "hdtn" in k:
        return "HĐTN"
    if "cong nghe" in k:
        return "Công nghệ"
    if "lich su" in k or "dia li" in k or "dia ly" in k:
        return "Lịch sử - Địa lí"

    # Inspect first few rows if heading wasn't structured
    sample = " ".join(
        c.text.strip()
        for r in tbl.rows[:3]
        for c in r.cells
    )
    ks = norm_key(sample)
    if "chao co" in ks or "shdc" in ks or "ten hoat dong" in ks:
        return "HĐTN"
    if "tiet ppct" in ks:
        return "Lịch sử - Địa lí"
    if "luyen tu va cau" in ks or "chu diem" in ks:
        return "Tiếng Việt"
    if "so chan" in ks or "tr 6" in ks or "100 000" in ks:
        return "Toán"
    return ""


def _parse_week_col(txt: str) -> Optional[int]:
    s = _clean_single_line(txt)
    if not s:
        return None
    if s.isdigit():
        w = int(s)
        return w if 1 <= w <= 52 else None
    m = re.match(r"^Tuần\s*(\d+)$", s, re.I)
    if m:
        w = int(m.group(1))
        return w if 1 <= w <= 52 else None
    return None


def _format_tv_lessons(rows: List[List[str]]) -> List[str]:
    """Convert KHDH Tiếng Việt week rows into ordered 7 timetable period strings."""
    out: List[str] = []
    seen_bai: set = set()

    for r in rows:
        chu_diem = _clean_single_line(r[1] if len(r) > 1 else "")
        bai_raw = _clean_single_line(r[2] if len(r) > 2 else "")
        title = _clean_single_line(r[3] if len(r) > 3 else "")
        dur = _clean_single_line(r[4] if len(r) > 4 else "")

        if not title:
            continue

        # Review / test week (e.g. Week 18: "Ôn tập tiết 1", "Kiểm tra Đọc (tiết 6)")
        if "on tap" in norm_key(chu_diem) or norm_key(title).startswith("on tap"):
            m_tiet = re.match(r"^Ôn\s*tập\s*tiết\s*(\d+)$", title, re.I)
            if m_tiet:
                theme = re.sub(r"\s*\([^)]*\)$", "", chu_diem).strip()
                text = f"{theme} – Tiết {m_tiet.group(1)}"
            else:
                text = title
            out.append(text)
            continue

        # Extract "Bài N" prefix when first introducing Bài N (matching T17 style)
        m_bai = re.match(r"^(Bài\s*\d+)", bai_raw, re.I)
        prefix = ""
        if m_bai:
            bai_key = norm_key(m_bai.group(1))
            is_new_bai = bai_key not in seen_bai
            seen_bai.add(bai_key)
            if is_new_bai and re.match(r"^(Đọc|Viết)\b", title, re.I):
                prefix = f"{m_bai.group(1)}: "

        m_double = re.search(r"\b2\s*tiết\b", dur, re.I)
        if m_double and "tiet 1" not in norm_key(title):
            out.append(f"{prefix}{title} (tiết 1)")
            out.append(f"{prefix}{title} (tiết 2)")
        else:
            out.append(f"{prefix}{title}")

    return out


def _format_toan_lessons(rows: List[List[str]]) -> List[str]:
    out: List[str] = []
    for r in rows:
        bai = _clean_single_line(r[2] if len(r) > 2 else "")
        tiet = _clean_single_line(r[4] if len(r) > 4 else "")
        # Normalize "(Tr 125)" / "(tr126)" -> "(Trang 125)" cleanly matching T17/T18
        tiet = re.sub(r"\(\s*[Tt]r\.?\s*(\d+)\s*\)", r"(Trang \1)", tiet)
        if bai and tiet:
            out.append(f"{bai}\n{tiet}")
        elif bai or tiet:
            out.append(bai or tiet)
    return out


def _format_khoahoc_lessons(rows: List[List[str]]) -> List[str]:
    out: List[str] = []
    for r in rows:
        bai = _clean_single_line(r[2] if len(r) > 2 else "")
        tiet_raw = _clean_single_line(r[4] if len(r) > 4 else "")
        if not bai:
            continue
        m_t = re.search(r"(Tiết\s*\d+)", tiet_raw, re.I)
        if m_t and "tiet" not in norm_key(bai):
            out.append(f"{bai} ({m_t.group(1)})")
        else:
            out.append(bai)
    return out


def _format_lsdl_lessons(rows: List[List[str]]) -> List[str]:
    out: List[str] = []
    for r in rows:
        bai = _clean_single_line(r[2] if len(r) > 2 else "")
        if bai:
            out.append(bai)
    return out


def _format_single_lesson_list(rows: List[List[str]], bai_col: int = 2, tiet_col: int = 4) -> List[str]:
    out: List[str] = []
    for r in rows:
        bai = _clean_single_line(r[bai_col] if len(r) > bai_col else "")
        tiet_raw = _clean_single_line(r[tiet_col] if len(r) > tiet_col else "")
        if not bai:
            continue
        m_t = re.search(r"(Tiết\s*\d+)", tiet_raw, re.I)
        if m_t and "tiet" not in norm_key(bai):
            out.append(f"{bai} ({m_t.group(1)})")
        elif tiet_raw and tiet_raw.lower() != "1 tiết" and tiet_raw not in bai:
            out.append(f"{bai} ({tiet_raw})")
        else:
            out.append(bai)
    return out


def _format_hdtn_lessons(rows: List[List[str]]) -> Dict[str, str]:
    """Return {'shdc': ..., 'hdtn': ..., 'shl': ...} for HĐTN."""
    res = {"shdc": "", "hdtn": "", "shl": ""}
    for r in rows:
        theme = _clean_single_line(r[1] if len(r) > 1 else "")
        theme = re.sub(r"\(\s*Thực hiện trong các Tuần[^)]*\)", "", theme, flags=re.I).strip()
        act = _clean_single_line(r[2] if len(r) > 2 else "")
        if not act:
            continue
        k = norm_key(act)
        if "shdc" in k or "chao co" in k:
            res["shdc"] = act
        elif "shl" in k or "sinh hoat lop" in k:
            res["shl"] = act
        else:
            res["hdtn"] = f"{theme}\n{act}" if theme else act
    return res


_CACHE_LOCK = threading.Lock()
_PARSE_LOCK = threading.Lock()
_KHDH_CACHE: Dict[Tuple[str, float], Dict[int, Dict[str, object]]] = {}
_TEMPLATE_CACHE: Dict[Tuple[str, float], Tuple[List[LbgSlotRow], str]] = {}


def _file_cache_key(path: str) -> Optional[Tuple[str, float]]:
    if not path or not os.path.exists(path):
        return None
    try:
        return (os.path.abspath(path), os.path.getmtime(path))
    except OSError:
        return None


def is_lbg_data_cached(template_path: str, khdh_path: str = "") -> bool:
    """Return True if both template and KHDH (when provided) are already cached in memory."""
    tk = _file_cache_key(template_path)
    if tk is None or tk not in _TEMPLATE_CACHE:
        return False
    if khdh_path and os.path.exists(khdh_path):
        kk = _file_cache_key(khdh_path)
        if kk is None or kk not in _KHDH_CACHE:
            return False
    return True


def _load_khdh_all_weeks_cached(khdh_path: str) -> Dict[int, Dict[str, object]]:
    """Parse all 35 weeks of all 7 KHDH subject tables once and cache by (abspath, mtime)."""
    key = _file_cache_key(khdh_path)
    if key is None:
        return {}

    with _PARSE_LOCK:
        with _CACHE_LOCK:
            cached = _KHDH_CACHE.get(key)
            if cached is not None:
                return cached

        doc = docx.Document(khdh_path)
        table_map = _detect_khdh_table_subjects(doc)
        raw_by_week_subj: Dict[int, Dict[str, List[List[str]]]] = {}

        for ti, subj in table_map.items():
            tbl = doc.tables[ti]
            for r in tbl.rows:
                cells = r.cells
                if not cells:
                    continue
                w = _parse_week_col(cells[0].text)
                if w is None:
                    continue
                seen_row_tcs = []
                vals = []
                for c in cells:
                    tc = c._tc
                    if any(tc is p for p in seen_row_tcs):
                        vals.append("")
                    else:
                        seen_row_tcs.append(tc)
                        vals.append(c.text)
                raw_by_week_subj.setdefault(w, {}).setdefault(subj, []).append(vals)

        formatted: Dict[int, Dict[str, object]] = {}
        for w, subj_map in raw_by_week_subj.items():
            res: Dict[str, object] = {}
            for subj, week_rows in subj_map.items():
                if subj == "Tiếng Việt":
                    res[subj] = _format_tv_lessons(week_rows)
                elif subj == "Toán":
                    res[subj] = _format_toan_lessons(week_rows)
                elif subj == "Khoa học":
                    res[subj] = _format_khoahoc_lessons(week_rows)
                elif subj == "Lịch sử - Địa lí":
                    res[subj] = _format_lsdl_lessons(week_rows)
                elif subj == "Đạo đức":
                    res[subj] = _format_single_lesson_list(week_rows, bai_col=2, tiet_col=4)
                elif subj == "Công nghệ":
                    res[subj] = _format_single_lesson_list(week_rows, bai_col=2, tiet_col=3)
                elif subj == "HĐTN":
                    res["HĐTN_MAP"] = _format_hdtn_lessons(week_rows)
            formatted[w] = res

        with _CACHE_LOCK:
            if len(_KHDH_CACHE) >= 4:
                _KHDH_CACHE.clear()
            _KHDH_CACHE[key] = formatted
        return formatted


def extract_khdh_lessons_for_week(khdh_path: str, week: int) -> Dict[str, object]:
    """Return cached KHDH lessons across all subjects for the specified week."""
    all_weeks = _load_khdh_all_weeks_cached(khdh_path)
    return all_weeks.get(week, {})


def extract_subject_folder_fallback(subjects_dir: str, week: int) -> Dict[str, List[str]]:
    """Fallback loader when KHDH is unavailable: reads lesson titles from weekly subject .docx files."""
    if not subjects_dir or not os.path.isdir(subjects_dir):
        return {}
    files = _find_week_docx_files(subjects_dir, week)
    out: Dict[str, List[str]] = {}
    for fp in files:
        blocks, _ = extract_lessons_from_docx(fp)
        for b in blocks:
            title = b.title.strip()
            if not title:
                continue
            if b.subject == "HĐTN":
                key = f"HĐTN:{b.sub_type}"
                out.setdefault(key, []).append(title)
            else:
                out.setdefault(b.subject, []).append(title)
    return out


def parse_lbg_template_slots(template_path: str) -> Tuple[List[LbgSlotRow], str]:
    """
    Read the 35 period rows & default signer from a Lịch Báo Giảng .docx template (cached by mtime).
    Tracks vertical <w:tc> identity cleanly so merged THỨ / BUỔI cells map cleanly.
    """
    key = _file_cache_key(template_path)
    if key is not None:
        with _CACHE_LOCK:
            cached = _TEMPLATE_CACHE.get(key)
            if cached is not None:
                return [replace(s) for s in cached[0]], cached[1]

    doc = docx.Document(template_path)
    if not doc.tables:
        raise ValueError("File mẫu Lịch báo giảng không chứa bảng thời khóa biểu.")

    tbl = doc.tables[0]
    day_tcs: List[object] = []
    slots: List[LbgSlotRow] = []

    for ri in range(1, len(tbl.rows)):
        row = tbl.rows[ri]
        if len(row.cells) < 5:
            continue

        c0_tc = row.cells[0]._tc
        day_idx = -1
        for i, prev_tc in enumerate(day_tcs):
            if c0_tc is prev_tc:
                day_idx = i
                break
        if day_idx < 0:
            day_tcs.append(c0_tc)
            day_idx = len(day_tcs) - 1

        day_txt = _clean_text(row.cells[0].text)
        session = _clean_single_line(row.cells[1].text)
        period = _clean_single_line(row.cells[2].text)
        subject = _clean_single_line(row.cells[3].text)
        lesson = _clean_text(row.cells[4].text)
        note = _clean_text(row.cells[5].text) if len(row.cells) > 5 else ""

        slots.append(
            LbgSlotRow(
                row_index=ri,
                day_index=min(day_idx, 4),
                day_label=day_txt,
                session=session,
                period=period,
                subject=subject,
                lesson=lesson,
                note=note,
            )
        )

    signer = "Nguyễn Ngọc Vinh"
    for p in reversed(doc.paragraphs):
        t = p.text.strip()
        if t and "kiểm tra" not in t.lower() and "ngày" not in t.lower() and "p. ht" not in t.lower() and "kí tên" not in t.lower() and "…" not in t:
            signer = t
            break

    if key is not None:
        with _CACHE_LOCK:
            if len(_TEMPLATE_CACHE) >= 6:
                _TEMPLATE_CACHE.clear()
            _TEMPLATE_CACHE[key] = ([replace(s) for s in slots], signer)

    return slots, signer


def build_lbg_preview_rows(
    template_path: str,
    week: int,
    monday_date: datetime.date,
    khdh_path: str = "",
    subjects_dir: str = "",
    mark_specialists_gvbm: bool = True,
    fill_daoduc_congnghe: bool = False,
) -> Tuple[List[LbgSlotRow], Dict[str, int]]:
    """
    Build all 35 weekly timetable rows using template structure + KHDH lessons
    (or weekly subject .docx fallback) and calculated Mon..Fri dates.
    """
    slots, _ = parse_lbg_template_slots(template_path)
    khdh_data = extract_khdh_lessons_for_week(khdh_path, week) if khdh_path else {}
    docx_fallback = extract_subject_folder_fallback(subjects_dir, week) if (not khdh_data and subjects_dir) else {}

    cursors: Dict[str, int] = {}
    hdtn_map = khdh_data.get("HĐTN_MAP") if isinstance(khdh_data.get("HĐTN_MAP"), dict) else {}

    def pop_lesson(subj: str) -> str:
        items = khdh_data.get(subj) or docx_fallback.get(subj) or []
        idx = cursors.get(subj, 0)
        cursors[subj] = idx + 1
        if isinstance(items, list) and idx < len(items):
            return items[idx]
        return ""

    stats = {"filled": 0, "gvbm": 0, "empty": 0}
    built: List[LbgSlotRow] = []

    for sl in slots:
        day_dt = monday_date + datetime.timedelta(days=sl.day_index)
        d_prefix = DAY_LABELS[sl.day_index] if 0 <= sl.day_index < len(DAY_LABELS) else sl.day_label.split("\n")[0]
        day_lbl = f"{d_prefix}\n{_fmt_short_dm(day_dt)}"

        subj_raw = sl.subject
        k_subj = norm_key(subj_raw)
        canon = canonical_subject(subj_raw)

        new_lesson = ""
        src_tag = "Mẫu"

        if "chao co" in k_subj or "shdc" in k_subj:
            new_lesson = (hdtn_map.get("shdc") or "").strip()
            if not new_lesson and "HĐTN:SHDC" in docx_fallback:
                new_lesson = docx_fallback["HĐTN:SHDC"][0]
            src_tag = "KHDH" if new_lesson else "Trống"
        elif "shtt" in k_subj or "gdngll" in k_subj or "sinh hoat" in k_subj:
            new_lesson = (hdtn_map.get("shl") or "").strip()
            if not new_lesson and "HĐTN:SHTT" in docx_fallback:
                new_lesson = docx_fallback["HĐTN:SHTT"][0]
            src_tag = "KHDH" if new_lesson else "Trống"
        elif canon == "HĐTN":
            new_lesson = (hdtn_map.get("hdtn") or "").strip()
            if not new_lesson and "HĐTN:HĐTN" in docx_fallback:
                new_lesson = docx_fallback["HĐTN:HĐTN"][0]
            src_tag = "KHDH" if new_lesson else "Trống"
        elif canon in ("Tiếng Việt", "Toán", "Khoa học", "Lịch sử - Địa lí"):
            new_lesson = pop_lesson(canon)
            src_tag = "KHDH" if new_lesson else "Trống"
        elif canon in ("Đạo đức", "Công nghệ"):
            if fill_daoduc_congnghe:
                new_lesson = pop_lesson(canon)
                src_tag = "KHDH" if new_lesson else ("GVBM" if mark_specialists_gvbm else "Trống")
                if not new_lesson and mark_specialists_gvbm:
                    new_lesson = "GVBM"
            else:
                new_lesson = "GVBM" if mark_specialists_gvbm else ""
                src_tag = "GVBM" if new_lesson else "Trống"
        elif canon in SPECIALIST_SUBJECTS:
            new_lesson = "GVBM" if mark_specialists_gvbm else ""
            src_tag = "GVBM" if new_lesson else "Trống"
        elif canon == "ISMART":
            # Match template's own GVBM slots (e.g. Mon Period 3 is GVBM while Tue/Thu/Fri Ismart stay blank or as template)
            new_lesson = sl.lesson if sl.lesson.upper() == "GVBM" else ""
            src_tag = "GVBM" if new_lesson else "Trống"
        elif canon == "STEM":
            new_lesson = ""
            src_tag = "Trống"
        else:
            new_lesson = pop_lesson(canon) or sl.lesson
            src_tag = "Mẫu" if new_lesson else "Trống"

        if new_lesson == "GVBM":
            stats["gvbm"] += 1
        elif new_lesson:
            stats["filled"] += 1
        else:
            stats["empty"] += 1

        built.append(
            LbgSlotRow(
                row_index=sl.row_index,
                day_index=sl.day_index,
                day_label=day_lbl,
                session=sl.session,
                period=sl.period,
                subject=subj_raw,
                lesson=new_lesson,
                note="",
                source_tag=src_tag,
            )
        )

    return built, stats


def _replace_para_text_keep_style(
    para,
    new_text: str,
    font_name: Optional[str] = None,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
):
    """Replace paragraph text while preserving the styling of its first meaningful run."""
    ref_run = para.runs[0] if para.runs else None
    ref_fn = font_name or (ref_run.font.name if ref_run and ref_run.font.name else "Times New Roman")
    ref_sz = size_pt or (ref_run.font.size.pt if ref_run and ref_run.font.size else None)
    ref_b = bold if bold is not None else (ref_run.bold if ref_run else None)
    ref_i = italic if italic is not None else (ref_run.italic if ref_run else None)

    for r in para.runs:
        r.text = ""

    lines = new_text.split("\n") if new_text else [""]
    for li, ln in enumerate(lines):
        target_p = para if li == 0 else None
        if target_p is not None:
            run = para.runs[0] if para.runs else para.add_run("")
            run.text = ln
        else:
            run = para.add_run("\n" + ln)
        run.font.name = ref_fn
        rpr = run._element.get_or_add_rPr()
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = docx.oxml.OxmlElement("w:rFonts")
            rpr.insert(0, rfonts)
        rfonts.set(qn("w:ascii"), ref_fn)
        rfonts.set(qn("w:hAnsi"), ref_fn)
        rfonts.set(qn("w:cs"), ref_fn)
        if ref_sz:
            run.font.size = Pt(ref_sz)
        if ref_b is not None:
            run.bold = ref_b
        if ref_i is not None:
            run.italic = ref_i


def _set_cell_multiline(
    cell,
    text: str,
    font_name: str = "Times New Roman",
    size_pt: float = 14.0,
    bold: bool = False,
    align=None,
):
    """Write single or multiline text cleanly into a cell, keeping paragraph 0 formatting."""
    # Capture reference formatting from paragraph 0 before clearing extras
    p0 = cell.paragraphs[0]
    ref_run = next((r for r in p0.runs if r.text), p0.runs[0] if p0.runs else None)
    eff_font = font_name or (ref_run.font.name if ref_run and ref_run.font.name else "Times New Roman")
    eff_size = size_pt or (ref_run.font.size.pt if ref_run and ref_run.font.size else 14.0)
    eff_align = align if align is not None else p0.alignment

    for extra_p in list(cell.paragraphs[1:]):
        elm = extra_p._element
        elm.getparent().remove(elm)

    if eff_align is not None:
        p0.alignment = eff_align

    lines = text.split("\n") if text else [""]
    _replace_para_text_keep_style(p0, lines[0], font_name=eff_font, size_pt=eff_size, bold=bold)
    for ln in lines[1:]:
        p_new = cell.add_paragraph()
        if eff_align is not None:
            p_new.alignment = eff_align
        p_new.paragraph_format.space_before = p0.paragraph_format.space_before
        p_new.paragraph_format.space_after = p0.paragraph_format.space_after
        _replace_para_text_keep_style(p_new, ln, font_name=eff_font, size_pt=eff_size, bold=bold)


def generate_lbg_docx(
    template_path: str,
    output_path: str,
    week: int,
    monday_date: datetime.date,
    rows: List[LbgSlotRow],
    signer_name: str = "Nguyễn Ngọc Vinh",
    font_name: str = "Giữ nguyên theo mẫu",
) -> str:
    """
    Generate the complete Lịch Báo Giảng .docx file preserving all borders,
    alternating green shading, column widths, merged cells, and footer layout.
    """
    doc = docx.Document(template_path)
    fri_date = monday_date + datetime.timedelta(days=4)

    # 1. Header title paragraph
    eff_font = font_name if (font_name and font_name != "Giữ nguyên theo mẫu") else "Times New Roman"
    title_str = f"TUẦN {week:02d}: Từ ngày {_fmt_full_dmy(monday_date)} - {_fmt_full_dmy(fri_date)}"
    for p in doc.paragraphs:
        if "TUẦN" in p.text.upper() or "TỪ NGÀY" in p.text.upper():
            _replace_para_text_keep_style(p, title_str, font_name=eff_font, size_pt=13.0, bold=True)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            break

    # 2. Timetable rows (35 periods)
    tbl = doc.tables[0]
    row_by_idx = {r.row_index: r for r in rows}
    updated_day_tcs: List[object] = []

    for ri in range(1, len(tbl.rows)):
        sl = row_by_idx.get(ri)
        if not sl:
            continue
        trow = tbl.rows[ri]

        # Column 0: Merged day cell (write once per unique <w:tc>)
        c0_tc = trow.cells[0]._tc
        if not any(c0_tc is x for x in updated_day_tcs):
            updated_day_tcs.append(c0_tc)
            _set_cell_multiline(
                trow.cells[0],
                sl.day_label,
                font_name=eff_font,
                size_pt=13.0,
                bold=False,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

        # Column 3 (Subject), Column 4 (Lesson), Column 5 (Note)
        _set_cell_multiline(
            trow.cells[3],
            sl.subject,
            font_name=eff_font,
            size_pt=13.0,
            bold=False,
            align=WD_ALIGN_PARAGRAPH.LEFT,
        )
        _set_cell_multiline(
            trow.cells[4],
            sl.lesson,
            font_name=eff_font,
            size_pt=14.0,
            bold=False,
            align=WD_ALIGN_PARAGRAPH.LEFT,
        )
        if len(trow.cells) > 5:
            _set_cell_multiline(
                trow.cells[5],
                sl.note,
                font_name=eff_font,
                size_pt=13.0,
                bold=False,
                align=WD_ALIGN_PARAGRAPH.LEFT,
            )

    # 3. Footer date year & signer name
    for p in doc.paragraphs:
        txt = p.text
        if "năm" in txt.lower() and ("kiểm tra" in txt.lower() or "ngày" in txt.lower()):
            updated = re.sub(r"năm\s*\d{4}", f"năm {fri_date.year}", txt, flags=re.I)
            _replace_para_text_keep_style(p, updated, font_name=eff_font)
        elif signer_name and ("nguyễn ngọc vinh" in txt.lower() or (txt.strip() and txt.startswith("\t") and "p. ht" not in txt.lower() and "kí tên" not in txt.lower())):
            tabs_prefix = "\t" * (len(txt) - len(txt.lstrip("\t")))
            _replace_para_text_keep_style(p, f"{tabs_prefix}{signer_name.strip()}", font_name=eff_font, size_pt=14.0)

    apply_font_to_docx(doc, font_name)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    return output_path
