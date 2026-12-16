# -*- coding: utf-8 -*-
"""
Core engine for merging weekly subject lesson plans (.docx) into a master
weekly teaching plan following the Week 1 format and Week N Lịch báo giảng.
"""

from __future__ import annotations

import copy
import hashlib
import io
import os
import re
import unicodedata
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph


# ---------------------------------------------------------------------------
# Text normalization & Vietnamese helpers
# ---------------------------------------------------------------------------

def strip_accents(text: str) -> str:
    if not text:
        return ""
    text = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def norm_key(text: str) -> str:
    s = strip_accents(text).lower()
    s = re.sub(r"[^a-z0-9\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


DAY_MAP = {
    "hai": ("Thứ hai", 0),
    "thu hai": ("Thứ hai", 0),
    "thu 2": ("Thứ hai", 0),
    "2": ("Thứ hai", 0),
    "ba": ("Thứ ba", 1),
    "thu ba": ("Thứ ba", 1),
    "thu 3": ("Thứ ba", 1),
    "3": ("Thứ ba", 1),
    "tu": ("Thứ tư", 2),
    "thu tu": ("Thứ tư", 2),
    "thu 4": ("Thứ tư", 2),
    "4": ("Thứ tư", 2),
    "nam": ("Thứ năm", 3),
    "thu nam": ("Thứ năm", 3),
    "thu 5": ("Thứ năm", 3),
    "5": ("Thứ năm", 3),
    "sau": ("Thứ sáu", 4),
    "thu sau": ("Thứ sáu", 4),
    "thu 6": ("Thứ sáu", 4),
    "6": ("Thứ sáu", 4),
}


def canonical_subject(raw: str) -> str:
    k = norm_key(raw)
    if not k:
        return ""
    if "shdc" in k or "chao co" in k:
        return "HĐTN"
    if "shtt" in k or "gdngll" in k or "sinh hoat lop" in k:
        return "HĐTN"
    if "hdtn" in k or "trai nghiem" in k:
        return "HĐTN"
    if "tieng viet" in k or k == "tv" or k.startswith("tv "):
        return "Tiếng Việt"
    if "toan" in k:
        return "Toán"
    if "lich su" in k or "lsdl" in k or "ls dl" in k or "dia li" in k or "dia ly" in k:
        return "Lịch sử - Địa lí"
    if "khoa hoc" in k or k == "kh" or k.startswith("kh "):
        return "Khoa học"
    if "dao duc" in k:
        return "Đạo đức"
    if "ismart" in k:
        return "ISMART"
    if k == "stem" or k.startswith("stem "):
        return "STEM"
    if "bddp" in k or "boi duong" in k:
        return "BDĐP"
    if "am nhac" in k:
        return "Âm nhạc"
    if "tieng anh" in k:
        return "Tiếng Anh"
    if "tin hoc" in k:
        return "Tin học"
    if "gdtc" in k or "the duc" in k:
        return "GDTC"
    if "mi thuat" in k or "my thuat" in k:
        return "Mĩ thuật"
    if "cong nghe" in k:
        return "Công nghệ"
    return raw.strip()


def detect_subject_from_filename(filename: str) -> str:
    k = norm_key(os.path.basename(filename))
    if "hdtn" in k or "trai nghiem" in k:
        return "HĐTN"
    if "khoa hoc" in k:
        return "Khoa học"
    if "lsdl" in k or "lich su" in k or "dia l" in k:
        return "Lịch sử - Địa lí"
    if "toan" in k:
        return "Toán"
    if k.startswith("tv ") or "tieng viet" in k or " tv " in k:
        return "Tiếng Việt"
    if "dao duc" in k:
        return "Đạo đức"
    return ""


# ---------------------------------------------------------------------------
# Data models
# ---------------------------------------------------------------------------

@dataclass
class TimetableSlot:
    row_index: int
    day_raw: str
    day_name: str
    date_label: str
    day_order: int
    session: str  # "Sáng" | "Chiều"
    period: str
    subject_raw: str
    subject: str
    lesson_raw: str
    note: str
    slot_type: str  # "lesson" | "gvbm" | "ismart" | "bddp"


@dataclass
class LessonBlock:
    id: str
    subject: str
    source_file: str
    header_lines: List[str]
    title: str
    lesson_num: str
    period_num: str
    sub_type: str  # SHDC | HĐTN | SHTT | Đọc | LTVC | Viết | Nói và nghe | Đọc mở rộng | ""
    is_double_period: bool
    sub_types: List[str] = field(default_factory=list)
    within_bai_index: int = 1
    elements: List[Any] = field(default_factory=list)
    source_doc: Any = None
    is_appendix: bool = False


@dataclass
class MatchResult:
    slot: TimetableSlot
    action: str  # "insert_lesson" | "merged_prev" | "gvbm" | "ismart" | "bddp" | "missing"
    matched_lesson: Optional[LessonBlock] = None
    warning: str = ""


# ---------------------------------------------------------------------------
# Timetable (Lịch báo giảng) parser
# ---------------------------------------------------------------------------

def parse_day_and_date(day_raw: str, default_year: str = "2026") -> Tuple[str, str, int, str]:
    """
    Convert cell text like 'Hai\n31/8' or 'Ba  \n08/09' into:
    (day_name='Thứ hai', date_label='07/09', day_order=0, full_date='Thứ hai ngày 07 tháng 09 năm 2026')
    """
    cleaned = re.sub(r"\s+", " ", day_raw.replace("\n", " ")).strip()
    date_m = re.search(r"(\d{1,2})\s*/\s*(\d{1,2})(?:\s*/\s*(\d{4}))?", cleaned)
    date_label = ""
    full_date = ""
    day_part = cleaned
    if date_m:
        dd = date_m.group(1).zfill(2)
        mm = date_m.group(2).zfill(2)
        yyyy = date_m.group(3) or default_year
        date_label = f"{dd}/{mm}"
        day_part = cleaned[:date_m.start()].strip()
    k = norm_key(day_part)
    day_name, day_order = DAY_MAP.get(k, (day_part.title() if day_part else "Thứ hai", 0))
    if date_m:
        dd_int = int(date_m.group(1))
        dd_str = f"{dd_int:02d}" if dd_int < 10 and "0" in date_m.group(1) else str(dd_int)
        mm_str = date_m.group(2).zfill(2)
        full_date = f"{day_name} ngày {dd_str} tháng {mm_str} năm {yyyy}"
    else:
        full_date = day_name
    return day_name, date_label, day_order, full_date


def _find_lbg_table_and_cols(doc: docx.Document) -> Tuple[Optional[Table], Tuple[int, int, int, int, int, int]]:
    """
    Find the Lịch báo giảng table in a Word document by inspecting Row 0/1 headers,
    returning (Table, (col_day, col_session, col_period, col_subject, col_lesson, col_note)).
    """
    if not doc.tables:
        return None, (0, 1, 2, 3, 4, 5)

    best_tbl = doc.tables[0]
    for tbl in doc.tables:
        if not tbl.rows:
            continue
        hdr = " ".join(norm_key(c.text) for c in tbl.rows[0].cells)
        if ("mon" in hdr and ("bai" in hdr or "tiet" in hdr)) or ("thu" in hdr and "buoi" in hdr):
            best_tbl = tbl
            break

    cols = [0, 1, 2, 3, 4, 5]
    if best_tbl.rows:
        hdr_cells = [norm_key(c.text) for c in best_tbl.rows[0].cells]
        for idx, h in enumerate(hdr_cells):
            if "thu" in h or "ngay" in h:
                cols[0] = idx
            elif "buoi" in h:
                cols[1] = idx
            elif h == "tiet" or h.startswith("tiet "):
                cols[2] = idx
            elif h == "mon" or h.startswith("mon "):
                cols[3] = idx
            elif "ten bai" in h or "noi dung" in h or "bai giang" in h:
                cols[4] = idx
            elif "ghi chu" in h:
                cols[5] = idx

    return best_tbl, (cols[0], cols[1], cols[2], cols[3], cols[4], cols[5])


def parse_lich_bao_giang(docx_path: str) -> Tuple[str, str, List[TimetableSlot], docx.Document]:
    """
    Parse the week title, year, and timetable table from a weekly Lịch báo giảng Word file.
    """
    doc = docx.Document(docx_path)
    week_title = ""
    year = "2026"
    for p in doc.paragraphs[:8]:
        t = p.text.strip()
        if t:
            if "tuan" in norm_key(t) or not week_title:
                week_title = t
                ym = re.search(r"(20\d{2})", t)
                if ym:
                    year = ym.group(1)
                if "tuan" in norm_key(t):
                    break

    table, (c_day, c_sess, c_per, c_subj, c_les, c_note) = _find_lbg_table_and_cols(doc)
    if table is None:
        raise ValueError(f"Không tìm thấy bảng Lịch báo giảng trong file: {docx_path}")

    slots: List[TimetableSlot] = []
    last_day_raw = ""
    last_session = "Sáng"

    for r_idx in range(1, len(table.rows)):
        cells = [c.text.strip() for c in table.rows[r_idx].cells]
        if len(cells) < 5:
            continue
        raw_day = cells[c_day] if c_day < len(cells) else ""
        day_raw = raw_day or last_day_raw
        if raw_day:
            last_day_raw = raw_day
        raw_sess = cells[c_sess] if c_sess < len(cells) else ""
        session_raw = raw_sess or last_session
        if raw_sess:
            last_session = "Chiều" if "chieu" in norm_key(raw_sess) else "Sáng"
        session = "Chiều" if "chieu" in norm_key(session_raw) else "Sáng"
        period = cells[c_per].strip() if c_per < len(cells) else ""
        subject_raw = re.sub(r"\s+", " ", cells[c_subj]).strip() if c_subj < len(cells) else ""
        lesson_raw = re.sub(r"\s+", " ", cells[c_les]).strip() if c_les < len(cells) else ""
        note = re.sub(r"\s+", " ", cells[c_note]).strip() if c_note < len(cells) else ""

        if not subject_raw and not lesson_raw:
            continue

        day_name, date_label, day_order, _ = parse_day_and_date(day_raw, year)
        subj = canonical_subject(subject_raw)
        lesson_k = norm_key(lesson_raw)

        if subj == "ISMART":
            slot_type = "ismart"
        elif subj == "STEM" and (not lesson_k or "gvbm" in lesson_k):
            slot_type = "stem"
        elif subj == "BDĐP":
            slot_type = "bddp"
        elif "gvbm" in lesson_k or subj in ("Âm nhạc", "Tiếng Anh", "Tin học", "GDTC", "Mĩ thuật", "Công nghệ"):
            slot_type = "gvbm"
        else:
            slot_type = "lesson"

        slots.append(
            TimetableSlot(
                row_index=r_idx,
                day_raw=day_raw,
                day_name=day_name,
                date_label=date_label,
                day_order=day_order,
                session=session,
                period=period,
                subject_raw=subject_raw,
                subject=subj,
                lesson_raw=lesson_raw,
                note=note,
                slot_type=slot_type,
            )
        )

    return week_title, year, slots, doc


# ---------------------------------------------------------------------------
# Subject lesson plan extractor
# ---------------------------------------------------------------------------

def _para_text(el: Any) -> str:
    if isinstance(el, CT_P):
        return (el.text or "").strip()
    return ""


def _has_page_break(el: Any) -> bool:
    if isinstance(el, CT_P):
        for br in el.findall(f".//{qn('w:br')}"):
            if br.get(qn("w:type")) == "page":
                return True
    return False


def _is_empty_or_pb_only(el: Any) -> bool:
    if isinstance(el, CT_P):
        txt = _para_text(el)
        if txt:
            return False
        # check if it has drawing/image
        if el.findall(f".//{qn('w:drawing')}") or el.findall(".//{urn:schemas-microsoft-com:vml}imagedata"):
            return False
        return True
    return False


def _is_lesson_start(
    elements: List[Any], idx: int, subject: str, seen_end_marker: bool
) -> bool:
    """Detect whether body element `idx` begins a new lesson or appendix."""
    el = elements[idx]
    if not isinstance(el, CT_P):
        return False
    txt = _para_text(el)
    if not txt:
        return False
    u = txt.upper()
    k = norm_key(txt)

    if idx == 0:
        return True

    # Appendix detection (e.g., Khoa học PHỤ LỤC: PHIẾU HỌC TẬP)
    if u.startswith("PHỤ LỤC") or k.startswith("phu luc"):
        return True

    # Only split after we've seen the end of the previous lesson (e.g. a table or IV. ĐIỀU CHỈNH)
    # or right after a page break paragraph
    prev_pb = idx > 0 and _has_page_break(elements[idx - 1])
    prev_empty_after_pb = (
        idx > 1 and _is_empty_or_pb_only(elements[idx - 1]) and _has_page_break(elements[idx - 2])
    )
    at_boundary = seen_end_marker or prev_pb or prev_empty_after_pb

    if not at_boundary:
        return False

    if "KẾ HOẠCH BÀI DẠY" in u:
        return True

    if subject == "Tiếng Việt":
        if re.match(r"^TUẦN\s+\d+", u):
            for j in range(idx + 1, min(idx + 3, len(elements))):
                if "KẾ HOẠCH BÀI DẠY" in _para_text(elements[j]).upper():
                    return True
        # Handle files like TV TUẦN 8 where lessons 2..4 begin directly with 'Bài 15:', 'Bài 16:' after page break
        if re.match(r"^BÀI\s+\d+\s*:", u):
            # Make sure we aren't just 1-3 lines after TUẦN / KẾ HOẠCH BÀI DẠY of the same lesson
            recent = " ".join(_para_text(elements[j]).upper() for j in range(max(0, idx - 3), idx))
            if "KẾ HOẠCH BÀI DẠY" not in recent and "CHỦ ĐIỂM" not in recent:
                return True

    if subject == "Lịch sử - Địa lí" and (
        k.startswith("lich su va dia li") or k.startswith("lich su va dia ly")
    ):
        return True

    if subject == "Đạo đức" and re.match(r"^TUẦN\s+\d+", u):
        return True

    if subject == "HĐTN" and (
        "KẾ HOẠCH BÀI DẠY" in u
        or re.match(r"^TUẦN\s+\d+", u)
        or "SINH HOẠT DƯỚI CỜ" in u
        or "HOẠT ĐỘNG GIÁO DỤC THEO CHỦ ĐỀ" in u
        or "SINH HOẠT LỚP" in u
    ):
        return True

    return False


def _extract_lesson_metadata(
    chunk: List[Any], subject: str, source_file: str, idx: int
) -> LessonBlock:
    header_lines: List[str] = []
    for el in chunk[:8]:
        if isinstance(el, CT_Tbl):
            break
        t = _para_text(el)
        if not t:
            continue
        u = t.upper()
        if u.startswith("I.") or u.startswith("I "):
            break
        header_lines.append(t)

    joined = " | ".join(header_lines)
    joined_k = norm_key(joined)
    is_appendix = any("PHỤ LỤC" in h.upper() for h in header_lines)

    # Extract bài number
    m_bai = re.search(r"(?:BÀI|CHỦ ĐỀ)\s*(\d+)", joined, re.IGNORECASE)
    lesson_num = f"Bài {m_bai.group(1)}" if m_bai else ""

    # Extract tiết number (handle 'TIẾT 1 - 2', '(TIẾT 1)', 'TIẾT 11: ... (TIẾT 1)')
    is_double = bool(re.search(r"tiết\s*\d+\s*[-–&]\s*\d+", joined, re.IGNORECASE))
    m_tiet_paren = re.search(r"\(\s*tiết\s*(\d+)\s*\)", joined, re.IGNORECASE)
    m_tiet_all = re.findall(r"tiết\s*(\d+(?:\s*[-–]\s*\d+)?)", joined, re.IGNORECASE)
    if m_tiet_paren:
        period_num = m_tiet_paren.group(1)
    elif m_tiet_all:
        period_num = m_tiet_all[-1]
    else:
        period_num = ""

    # Sub-type classification
    sub_type = ""
    sub_types: List[str] = []
    if subject == "HĐTN":
        # Check header + first ~12 paragraphs of body for SHDC / SHTT / HĐGD clues
        hdtn_ctx = norm_key(" ".join(_para_text(el) for el in chunk[:14] if isinstance(el, CT_P)))
        if "sinh hoat duoi co" in joined_k or "sinh hoat duoi co" in hdtn_ctx:
            sub_type = "SHDC"
        elif (
            "sinh hoat lop" in joined_k
            or "sinh hoat lop" in hdtn_ctx
            or "uu diem, han che" in hdtn_ctx
            or "tong ket tuan" in hdtn_ctx
        ):
            sub_type = "SHTT"
        elif "hoat dong giao duc theo chu de" in joined_k or "hoat dong giao duc theo chu de" in hdtn_ctx:
            sub_type = "HĐTN"
        else:
            # Handle cumulative period numbers (e.g., 22, 23, 24 or 25, 26, 27)
            p_digits = re.findall(r"\d+", period_num)
            p_int = int(p_digits[0]) if p_digits else idx
            mod = p_int % 3
            sub_type = "SHDC" if mod == 1 else ("HĐTN" if mod == 2 else "SHTT")
        sub_types = [sub_type]
    elif subject == "Tiếng Việt":
        # Preserve ':' and '-' on accented-stripped header so 'ĐỌC - ...' and 'VIẾT - ...' match accurately
        tv_raw = strip_accents(joined).lower()
        tv_raw = re.sub(r"\btieng\s+viet\b", " ", tv_raw)
        if re.search(r"\bdoc\s*[-:]", tv_raw) or re.search(r"\btiet\s*\d+(?:\s*[-–]\s*\d+)?\s*:\s*doc\b", tv_raw):
            sub_types.append("Đọc")
        if "luyen tu va cau" in tv_raw or "ltvc" in tv_raw:
            sub_types.append("LTVC")
        if re.search(r"\bviet\s*[-:]", tv_raw) or re.search(r"\btiet\s*\d+(?:\s*[-–]\s*\d+)?\s*:\s*viet\b", tv_raw):
            sub_types.append("Viết")
        if "noi va nghe" in tv_raw:
            sub_types.append("Nói và nghe")
        if "doc mo rong" in tv_raw:
            sub_types.append("Đọc mở rộng")
        if sub_types:
            sub_type = sub_types[0]
        if len(sub_types) >= 2:
            is_double = True

    # Build clean human title from meaningful header lines
    meaningful = [
        h for h in header_lines
        if not any(
            skip in h.upper()
            for skip in ["KẾ HOẠCH BÀI DẠY", "THỜI GIAN THỰC HIỆN"]
        )
        and not re.match(r"^TUẦN\s*\d+$", h.strip(), re.IGNORECASE)
    ]
    title = " — ".join(meaningful) if meaningful else os.path.basename(source_file)

    return LessonBlock(
        id=f"{subject}#{idx}",
        subject=subject,
        source_file=source_file,
        header_lines=header_lines,
        title=title,
        lesson_num=lesson_num,
        period_num=period_num,
        sub_type=sub_type,
        is_double_period=is_double,
        sub_types=sub_types,
        elements=chunk,
        is_appendix=is_appendix,
    )


def extract_lessons_from_docx(docx_path: str, subject_override: str = "") -> Tuple[List[LessonBlock], Optional[LessonBlock]]:
    """
    Split a subject weekly Word file into ordered LessonBlocks + optional AppendixBlock.
    """
    doc = docx.Document(docx_path)
    subject = subject_override or detect_subject_from_filename(docx_path)
    if not subject:
        first_txt = " ".join(p.text for p in doc.paragraphs[:6])
        subject = canonical_subject(first_txt)

    body_els = [
        el for el in doc.element.body
        if isinstance(el, (CT_P, CT_Tbl))
    ]

    start_indices: List[int] = []
    seen_end_marker = False
    for idx, el in enumerate(body_els):
        if _is_lesson_start(body_els, idx, subject, seen_end_marker):
            start_indices.append(idx)
            seen_end_marker = False
        else:
            if isinstance(el, CT_Tbl):
                seen_end_marker = True
            elif isinstance(el, CT_P):
                u = _para_text(el).upper()
                if "ĐIỀU CHỈNH SAU" in u or "PHỤ LỤC" in u:
                    seen_end_marker = True

    if not start_indices:
        start_indices = [0]

    lessons: List[LessonBlock] = []
    appendix: Optional[LessonBlock] = None

    for i, start in enumerate(start_indices):
        end = start_indices[i + 1] if i + 1 < len(start_indices) else len(body_els)
        chunk = body_els[start:end]
        # Trim leading/trailing empty/page-break paragraphs
        while chunk and _is_empty_or_pb_only(chunk[0]):
            chunk.pop(0)
        while chunk and _is_empty_or_pb_only(chunk[-1]):
            chunk.pop()
        if not chunk:
            continue
        blk = _extract_lesson_metadata(chunk, subject, docx_path, i + 1)
        blk.source_doc = doc
        if blk.is_appendix:
            appendix = blk
        else:
            lessons.append(blk)

    # Track 1-based lesson order within the same Bài X (helps map Tiết 1, 2 to cumulative Tiết 13, 14)
    bai_counter: Dict[str, int] = {}
    for lb in lessons:
        bkey = lb.lesson_num or lb.subject
        bai_counter[bkey] = bai_counter.get(bkey, 0) + 1
        lb.within_bai_index = bai_counter[bkey]

    return lessons, appendix


# ---------------------------------------------------------------------------
# Smart Timetable <-> Lesson Matcher
# ---------------------------------------------------------------------------

def _score_match(slot: TimetableSlot, lesson: LessonBlock) -> Tuple[float, bool]:
    """
    Return (score, explicit_bai_mismatch).
    Strictly respects the subject & lesson/period specified in Lịch báo giảng.
    """
    s_k = norm_key(slot.lesson_raw)
    l_k = norm_key(lesson.title)
    score = 0.0

    # HĐTN strict role matching
    if slot.subject == "HĐTN":
        sk = norm_key(slot.subject_raw)
        if ("shdc" in sk or "chao co" in sk or "chao co" in s_k or "sinh hoat duoi co" in s_k) and lesson.sub_type == "SHDC":
            return 100.0, False
        if ("shtt" in sk or "gdngll" in sk or "sinh hoat lop" in sk or "sinh hoat lop" in s_k or "shl" in sk or "shl" in s_k) and lesson.sub_type == "SHTT":
            return 100.0, False
        if ("hdtn" in sk and "chao co" not in sk and "shdc" not in sk and "shtt" not in sk) and lesson.sub_type == "HĐTN":
            return 100.0, False
        return -10.0, False

    # Tiếng Việt sub-type matching (supports multi-skill blocks like ['Đọc', 'LTVC'])
    if slot.subject == "Tiếng Việt":
        slot_sub = ""
        if "doc mo rong" in s_k:
            slot_sub = "Đọc mở rộng"
        elif "ltvc" in s_k or "luyen tu va cau" in s_k:
            slot_sub = "LTVC"
        elif "noi va nghe" in s_k:
            slot_sub = "Nói và nghe"
        elif s_k.startswith("viet") or " viet " in f" {s_k} ":
            slot_sub = "Viết"
        elif s_k.startswith("doc") or " doc " in f" {s_k} ":
            slot_sub = "Đọc"

        l_subs = lesson.sub_types or ([lesson.sub_type] if lesson.sub_type else [])
        if slot_sub and l_subs:
            if slot_sub in l_subs:
                score += 45.0
            else:
                score -= 50.0

        # Distinguish 'Lập dàn ý' / 'Tìm ý' vs 'Viết đoạn văn'
        if "dan y" in s_k and "tim y" in l_k:
            score += 35.0
        if "tim y" in s_k and "tim y" in l_k:
            score += 35.0
        if "viet doan van" in s_k and "viet doan van" in l_k and "tim y" not in l_k and "tra bai" not in l_k:
            score += 30.0
        if "tra bai" in s_k and "tra bai" in l_k:
            score += 35.0

    # Bài X match — strongly penalize mismatched Bài numbers so a wrong Bài doesn't jump ahead
    m_sb = re.search(r"bai\s*(\d+)", s_k)
    m_lb = re.search(r"bai\s*(\d+)", l_k)
    bai_mismatch = False
    if m_sb and m_lb:
        if m_sb.group(1) == m_lb.group(1):
            score += 40.0
        else:
            score -= 100.0
            bai_mismatch = True

    # Tiết Y match (exact period or relative within_bai_index for cumulative Tiết 13, 14)
    m_st = re.search(r"(?:\btiet\b|\bt)\s*(\d+)", s_k)
    if m_st and lesson.period_num:
        t_req = m_st.group(1)
        t_nums = re.findall(r"\d+", lesson.period_num)
        if t_req in t_nums:
            score += 25.0
        elif int(t_req) == lesson.within_bai_index and all(int(x) > 6 for x in t_nums):
            score += 20.0
        else:
            score -= 12.0

    # Word token overlap (excluding very common stopwords)
    stop = {"bai", "tiet", "trang", "tr", "va", "cua", "cho", "trong", "voi", "tich", "hop", "nls", "ai", "qcn", "stem", "bvmt", "kns"}
    s_tokens = {w for w in s_k.split() if len(w) > 1 and w not in stop}
    l_tokens = {w for w in l_k.split() if len(w) > 1 and w not in stop}
    if s_tokens and l_tokens:
        overlap = len(s_tokens & l_tokens)
        score += overlap * 6.0

    return score, bai_mismatch


def _detect_tv_slot_skill(slot: TimetableSlot) -> str:
    s_k = norm_key(slot.lesson_raw)
    if "doc mo rong" in s_k:
        return "Đọc mở rộng"
    if "ltvc" in s_k or "luyen tu va cau" in s_k:
        return "LTVC"
    if "noi va nghe" in s_k:
        return "Nói và nghe"
    if s_k.startswith("viet") or " viet " in f" {s_k} ":
        return "Viết"
    if s_k.startswith("doc") or " doc " in f" {s_k} ":
        return "Đọc"
    return ""


def match_timetable_to_lessons(
    slots: List[TimetableSlot],
    lessons_by_subject: Dict[str, List[LessonBlock]],
    include_dao_duc_even_if_gvbm: bool = False,
) -> List[MatchResult]:
    """
    Match each timetable slot (top-to-bottom, Monday to Friday) to a LessonBlock.
    Follows the exact order, subjects, and lessons in Lịch báo giảng.
    Supports multi-period blocks (like Tiếng Việt TIẾT 1 - 2) without duplicating
    when consecutive periods teach the same skill, while allowing distinct skills
    (e.g. Đọc + LTVC or Viết + Đọc mở rộng) to both resolve properly.
    """
    usage_count: Dict[str, int] = {}
    results: List[MatchResult] = []
    last_inserted_lesson_id: Optional[str] = None
    last_inserted_skill: str = ""

    for slot in slots:
        if slot.slot_type == "ismart":
            results.append(MatchResult(slot=slot, action="ismart"))
            last_inserted_lesson_id = None
            last_inserted_skill = ""
            continue
        if slot.slot_type == "stem":
            if lessons_by_subject.get("STEM"):
                pass  # user provided a STEM lesson file, match it!
            else:
                results.append(MatchResult(slot=slot, action="stem"))
                last_inserted_lesson_id = None
                last_inserted_skill = ""
                continue
        if slot.slot_type == "bddp":
            results.append(MatchResult(slot=slot, action="bddp"))
            last_inserted_lesson_id = None
            last_inserted_skill = ""
            continue
        if slot.slot_type == "gvbm":
            if (
                include_dao_duc_even_if_gvbm
                and slot.subject == "Đạo đức"
                and lessons_by_subject.get("Đạo đức")
            ):
                pass  # fall through to lesson matching
            else:
                results.append(MatchResult(slot=slot, action="gvbm"))
                last_inserted_lesson_id = None
                last_inserted_skill = ""
                continue

        candidates = lessons_by_subject.get(slot.subject, [])
        if not candidates:
            results.append(
                MatchResult(
                    slot=slot,
                    action="gvbm" if slot.subject == "Đạo đức" else "missing",
                    warning=f"Không có file bài giảng cho môn {slot.subject}",
                )
            )
            last_inserted_lesson_id = None
            last_inserted_skill = ""
            continue

        # Available candidates: normally capacity 1, or capacity 2 if is_double_period
        avail = []
        for idx, cand in enumerate(candidates):
            cap = 2 if cand.is_double_period else 1
            used = usage_count.get(cand.id, 0)
            if used < cap:
                avail.append((idx, cand))

        if not avail:
            results.append(
                MatchResult(
                    slot=slot,
                    action="missing",
                    warning=f"Đã hết bài trong file {slot.subject} cho tiết này",
                )
            )
            last_inserted_lesson_id = None
            last_inserted_skill = ""
            continue

        # Score available lessons
        scored = []
        for idx, cand in avail:
            sc, bm = _score_match(slot, cand)
            scored.append((sc, -idx, bm, cand))
        scored.sort(reverse=True)
        best_score, _, bai_mismatch, best_cand = scored[0]

        # If score is <= 0 (e.g. outdated TKB title or Bài mismatch), pick first unused in natural order
        warning = ""
        if best_score <= 0 or bai_mismatch:
            if best_score <= 0:
                best_cand = avail[0][1]
            if slot.lesson_raw and (best_score < 0 or bai_mismatch):
                warning = f"TKB ghi '{slot.lesson_raw}' → Tự động lấy bài phù hợp: {best_cand.title}"
            elif best_score == 0:
                warning = f"Khớp theo thứ tự: {best_cand.title}"

        usage_count[best_cand.id] = usage_count.get(best_cand.id, 0) + 1
        cur_skill = _detect_tv_slot_skill(slot) if slot.subject == "Tiếng Việt" else ""

        # Merge consecutive slots ONLY if they belong to the same 2-period lesson AND same skill
        # (e.g. Đọc tiết 1 + Đọc tiết 2); do NOT merge if consecutive slots are distinct skills (Viết + Đọc mở rộng)
        same_skill_merge = (
            not cur_skill
            or not last_inserted_skill
            or cur_skill == last_inserted_skill
            or len(best_cand.sub_types) <= 1
        )
        if best_cand.is_double_period and last_inserted_lesson_id == best_cand.id and same_skill_merge:
            results.append(
                MatchResult(
                    slot=slot,
                    action="merged_prev",
                    matched_lesson=best_cand,
                    warning="Gộp cùng tiết liền trước (bài 2 tiết)",
                )
            )
        else:
            results.append(
                MatchResult(
                    slot=slot,
                    action="insert_lesson",
                    matched_lesson=best_cand,
                    warning=warning,
                )
            )
            last_inserted_lesson_id = best_cand.id
            last_inserted_skill = cur_skill

    return results


# ---------------------------------------------------------------------------
# XML Deep-Cloning with Relationship (Image/Link) & Style Preservation
# ---------------------------------------------------------------------------

def _ensure_styles_from_source(source_doc: docx.Document, target_doc: docx.Document, el: Any) -> None:
    """Copy any referenced pStyle/tblStyle/rStyle missing in target_doc."""
    target_styles_el = target_doc.styles.element
    existing_ids = {
        s.get(qn("w:styleId"))
        for s in target_styles_el.findall(qn("w:style"))
    }
    source_styles_el = source_doc.styles.element
    needed = set()
    for tag, attr in [("w:pStyle", "w:val"), ("w:tblStyle", "w:val"), ("w:rStyle", "w:val")]:
        for node in el.findall(f".//{qn(tag)}"):
            val = node.get(qn(attr))
            if val and val not in existing_ids:
                needed.add(val)

    if not needed:
        return

    for s in source_styles_el.findall(qn("w:style")):
        sid = s.get(qn("w:styleId"))
        if sid in needed and sid not in existing_ids:
            target_styles_el.append(copy.deepcopy(s))
            existing_ids.add(sid)


class DocxCloner:
    """Deep-clones XML elements from any source Document into a target Document safely."""

    def __init__(self, target_doc: docx.Document):
        self.target_doc = target_doc
        self.image_cache: Dict[str, Any] = {}  # sha256 -> ImagePart
        self.rel_map_cache: Dict[Tuple[int, str], str] = {}  # (id(source_doc), src_rId) -> dst_rId
        self.docpr_counter = 1000

    def clone(self, source_doc: docx.Document, element: Any) -> Any:
        _ensure_styles_from_source(source_doc, self.target_doc, element)
        cloned = copy.deepcopy(element)
        self._remap_relationships(source_doc, cloned)
        self._renumber_docpr(cloned)
        return cloned

    def _remap_relationships(self, source_doc: docx.Document, node: Any) -> None:
        r_attrs = [qn("r:embed"), qn("r:link"), qn("r:id")]
        src_part = source_doc.part
        dst_part = self.target_doc.part
        doc_key = id(source_doc)

        for el in node.iter():
            for attr in r_attrs:
                src_rid = el.get(attr)
                if not src_rid:
                    continue
                cache_key = (doc_key, src_rid)
                if cache_key in self.rel_map_cache:
                    el.set(attr, self.rel_map_cache[cache_key])
                    continue
                rel = src_part.rels.get(src_rid)
                if rel is None:
                    continue
                if rel.is_external:
                    new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    self.rel_map_cache[cache_key] = new_rid
                    el.set(attr, new_rid)
                elif "image" in rel.reltype:
                    img_part = rel.target_part
                    blob = img_part.blob
                    digest = hashlib.sha256(blob).hexdigest()
                    if digest in self.image_cache:
                        new_img_part = self.image_cache[digest]
                        new_rid = dst_part.relate_to(new_img_part, rel.reltype)
                    else:
                        # Create a fresh ImagePart inside target_doc via temporary image stream
                        new_rid, _ = dst_part.get_or_add_image(io.BytesIO(blob))
                        new_img_part = dst_part.rels[new_rid].target_part
                        self.image_cache[digest] = new_img_part
                    self.rel_map_cache[cache_key] = new_rid
                    el.set(attr, new_rid)

    def _renumber_docpr(self, node: Any) -> None:
        for docpr in node.findall(f".//{qn('wp:docPr')}"):
            self.docpr_counter += 1
            docpr.set("id", str(self.docpr_counter))


# ---------------------------------------------------------------------------
# Week 1 style header / separator / placeholder builders
# ---------------------------------------------------------------------------

def _add_styled_paragraph(
    doc: docx.Document,
    text: str,
    align: Optional[WD_ALIGN_PARAGRAPH] = None,
    bold: bool = False,
    italic: bool = False,
    size_pt: float = 14.0,
    color_hex: Optional[str] = None,
    space_before: float = 0,
    space_after: float = 0,
) -> Paragraph:
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.name = "Times New Roman"
    run.font.size = Pt(size_pt)
    if color_hex:
        run.font.color.rgb = RGBColor.from_string(color_hex)
    return p


def _add_page_break(doc: docx.Document) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run()
    run.add_break(docx.enum.text.WD_BREAK.PAGE)


def _add_separator(doc: docx.Document) -> None:
    _add_styled_paragraph(
        doc,
        "-----------------------------------------------",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        bold=False,
        italic=False,
        size_pt=14.0,
        space_before=4,
        space_after=4,
    )


def _add_day_morning_header(doc: docx.Document, full_date: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    r1 = p.add_run("Buổi sáng")
    r1.bold = True
    r1.italic = True
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(14)

    r_sp = p.add_run("                                            ")
    r_sp.font.name = "Times New Roman"
    r_sp.font.size = Pt(14)

    r2 = p.add_run(full_date)
    r2.bold = True
    r2.italic = True
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(14)


def _add_afternoon_header(doc: docx.Document) -> None:
    _add_styled_paragraph(
        doc,
        "Buổi chiều",
        align=None,
        bold=True,
        italic=True,
        size_pt=14.0,
        space_before=4,
        space_after=4,
    )


def _add_placeholder(doc: docx.Document, slot: TimetableSlot) -> None:
    if slot.slot_type == "ismart":
        _add_styled_paragraph(
            doc,
            "ISMART",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=True,
            size_pt=14.0,
            space_before=2,
            space_after=2,
        )
    elif slot.slot_type == "stem":
        _add_styled_paragraph(
            doc,
            "STEM",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=True,
            size_pt=14.0,
            space_before=2,
            space_after=2,
        )
    elif slot.slot_type == "bddp":
        _add_styled_paragraph(
            doc,
            "Bồi dưỡng – phụ đạo",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=True,
            size_pt=14.0,
            space_before=2,
            space_after=2,
        )
    else:
        subj_upper = slot.subject_raw.upper() if slot.subject_raw else slot.subject.upper()
        _add_styled_paragraph(
            doc,
            subj_upper,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=False,
            size_pt=14.0,
            space_before=2,
            space_after=0,
        )
        _add_styled_paragraph(
            doc,
            "(GVBM)",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=True,
            size_pt=14.0,
            space_before=0,
            space_after=2,
        )


def _extract_week_number(week_title: str, lbg_doc: docx.Document, lbg_path: str) -> Optional[int]:
    """Extract target week number (1..52) from week_title, headers, or filename."""
    m = re.search(r"tuần\s*0*(\d+)", week_title, re.IGNORECASE)
    if m:
        return int(m.group(1))
    for s in lbg_doc.sections:
        for hdr in (s.header, s.first_page_header, s.even_page_header):
            txt = "".join((t.text or "") for t in hdr._element.findall(f".//{qn('w:t')}"))
            m = re.search(r"tuần\s*0*(\d+)", txt, re.IGNORECASE)
            if m:
                return int(m.group(1))
    m = re.search(r"(?:tuần|tuan)[\s_-]*0*(\d+)", os.path.basename(lbg_path), re.IGNORECASE)
    if m:
        return int(m.group(1))
    return None


def _replace_week_number_in_xml(root_el: Any, target_week: int) -> int:
    """
    Replace 'tuần X' / 'TUẦN 0X' across runs inside every <w:p> of `root_el`
    (including textboxes and tables in Word headers/footers) while preserving exact
    per-run formatting, spacing, fonts, and colors.
    """
    replaced = 0
    for p_el in root_el.findall(f".//{qn('w:p')}"):
        t_els = p_el.findall(f".//{qn('w:t')}")
        if not t_els:
            continue
        spans = []
        pos = 0
        chunks = []
        for t_el in t_els:
            txt = t_el.text or ""
            spans.append((pos, pos + len(txt), t_el))
            chunks.append(txt)
            pos += len(txt)
        full_txt = "".join(chunks)
        matches = list(re.finditer(r"(tuần\s*)(\d+)", full_txt, re.IGNORECASE))
        if not matches:
            continue
        # Apply replacements from right to left so earlier offsets remain valid
        for m in reversed(matches):
            old_num = m.group(2)
            new_num = f"{target_week:02d}" if (len(old_num) >= 2 and old_num.startswith("0") and target_week < 10) else str(target_week)
            g_start, g_end = m.start(2), m.end(2)
            first_hit = True
            for s_pos, e_pos, t_el in spans:
                if e_pos <= g_start or s_pos >= g_end:
                    continue
                cur = t_el.text or ""
                local_start = max(0, g_start - s_pos)
                local_end = min(len(cur), g_end - s_pos)
                if first_hit:
                    t_el.text = cur[:local_start] + new_num + cur[local_end:]
                    first_hit = False
                else:
                    t_el.text = cur[:local_start] + cur[local_end:]
                if t_el.text and (t_el.text[0].isspace() or t_el.text[-1].isspace()):
                    t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            replaced += 1
    return replaced


def _set_para_text_preserving_style(p_el: Any, new_text: str) -> None:
    """Replace text inside a <w:p> while keeping its exact <w:pPr> and first <w:rPr>."""
    runs = p_el.findall(qn("w:r"))
    if runs:
        first_r = runs[0]
        for r in runs[1:]:
            p_el.remove(r)
        # Keep only rPr and a single w:t in first_r; also strip stray proofErr
        for pe in p_el.findall(qn("w:proofErr")):
            p_el.remove(pe)
        rpr = first_r.find(qn("w:rPr"))
        for child in list(first_r):
            if child is not rpr:
                first_r.remove(child)
        lines = new_text.split("\n")
        for i, line in enumerate(lines):
            if i > 0:
                first_r.append(OxmlElement("w:br"))
            t_el = OxmlElement("w:t")
            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_el.text = line
            first_r.append(t_el)
    else:
        r_el = OxmlElement("w:r")
        ppr = p_el.find(qn("w:pPr"))
        if ppr is not None:
            ppr_rpr = ppr.find(qn("w:rPr"))
            if ppr_rpr is not None:
                r_el.append(copy.deepcopy(ppr_rpr))
        t_el = OxmlElement("w:t")
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = new_text
        r_el.append(t_el)
        p_el.append(r_el)


def _set_cell_text_preserving_style(cell: Any, new_text: str) -> None:
    """Update text inside a table cell while preserving <w:tcPr>, <w:pPr>, and <w:rPr>."""
    tc = cell._tc
    ps = tc.findall(qn("w:p"))
    if not ps:
        p = OxmlElement("w:p")
        tc.append(p)
        _set_para_text_preserving_style(p, new_text)
        return
    for p in ps[1:]:
        tc.remove(p)
    _set_para_text_preserving_style(ps[0], new_text)


def _clone_proto(proto_el: Any, cloner: Optional[DocxCloner] = None) -> Any:
    cloned = copy.deepcopy(proto_el)
    if cloner is not None:
        cloner._renumber_docpr(cloned)
    return cloned


def _update_morning_header_from_proto(proto_p: Any, full_date: str) -> Any:
    """Clone master template's morning header paragraph and swap in the new day/date."""
    cloned = copy.deepcopy(proto_p)
    runs = cloned.findall(qn("w:r"))
    date_start_idx = None
    for idx, r in enumerate(runs):
        txt = "".join((t.text or "") for t in r.findall(qn("w:t")))
        k = norm_key(txt)
        if k.startswith("thu") or "ngay" in k:
            date_start_idx = idx
            break

    if date_start_idx is not None:
        target_r = runs[date_start_idx]
        for r in runs[date_start_idx + 1 :]:
            cloned.remove(r)
        rpr = target_r.find(qn("w:rPr"))
        for child in list(target_r):
            if child is not rpr:
                target_r.remove(child)
        t_el = OxmlElement("w:t")
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t_el.text = full_date
        target_r.append(t_el)
        return cloned

    # Fallback: replace whole text cleanly keeping template style
    _set_para_text_preserving_style(cloned, f"Buổi sáng                                            {full_date}")
    return cloned


def _extract_master_template_elements(out_doc: docx.Document) -> Dict[str, Any]:
    """
    Inspect `1. File Tuần mẫu (.docx)` before stripping its lesson middle section so
    all banners, Table 0 styling, day headers, separators, GVBM placeholders,
    subject title styles, and closing/signature blocks are preserved 100%.
    """
    body = out_doc.element.body
    children = list(body)
    sect_pr = body.find(qn("w:sectPr"))
    end_limit = children.index(sect_pr) if sect_pr is not None else len(children)

    tpl_lbg_tbl, _ = _find_lbg_table_and_cols(out_doc)
    tbl0_idx = None
    for idx in range(end_limit):
        if isinstance(children[idx], CT_Tbl):
            if tpl_lbg_tbl is None or children[idx] is tpl_lbg_tbl._tbl:
                tbl0_idx = idx
                break

    start_after_tbl0 = (tbl0_idx + 1) if tbl0_idx is not None else 0

    # Find first lesson/day marker after Table 0
    first_lesson_idx = start_after_tbl0
    for idx in range(start_after_tbl0, end_limit):
        el = children[idx]
        if isinstance(el, CT_Tbl):
            first_lesson_idx = idx
            break
        if isinstance(el, CT_P):
            k = norm_key(_para_text(el))
            if k.startswith("buoi sang") or "ke hoach bai day" in k or "chao co" in k:
                first_lesson_idx = idx
                break

    # Preserve any non-empty/decorative elements between Table 0 and first lesson
    between_elements: List[Any] = []
    for idx in range(start_after_tbl0, first_lesson_idx):
        el = children[idx]
        if isinstance(el, CT_Tbl):
            between_elements.append(copy.deepcopy(el))
        elif isinstance(el, CT_P):
            has_bdr = el.find(f".//{qn('w:pBdr')}") is not None
            if not _is_empty_or_pb_only(el) or has_bdr:
                between_elements.append(copy.deepcopy(el))

    # Find suffix start: walk backward from end_limit past signature tables/notes
    # stopping right after the last lesson's 'IV. ĐIỀU CHỈNH...' (+ dotted lines) or last lesson table
    last_lesson_end_idx = first_lesson_idx
    for idx in range(start_after_tbl0, end_limit):
        el = children[idx]
        if isinstance(el, CT_P):
            u = _para_text(el).upper()
            if "ĐIỀU CHỈNH SAU" in u:
                last_lesson_end_idx = idx
                # Include trailing dotted lines belonging to IV. ĐIỀU CHỈNH
                j = idx + 1
                while j < end_limit and isinstance(children[j], CT_P):
                    jt = _para_text(children[j])
                    if jt and set(jt) <= {".", "…", " "}:
                        last_lesson_end_idx = j
                        j += 1
                    else:
                        break

    suffix_elements: List[Any] = []
    if last_lesson_end_idx > first_lesson_idx:
        for idx in range(last_lesson_end_idx + 1, end_limit):
            el = children[idx]
            if isinstance(el, CT_P) and _is_empty_or_pb_only(el) and not suffix_elements:
                continue
            suffix_elements.append(copy.deepcopy(el))
    else:
        # Fallback: check last 2 tables if they look like signature tables
        tbls = [el for el in children[start_after_tbl0:end_limit] if isinstance(el, CT_Tbl)]
        for tbl in tbls[-2:]:
            txt = "".join((t.text or "") for t in tbl.findall(f".//{qn('w:t')}"))
            if "Giáo viên" in txt or "BGH" in txt or "Tổ trưởng" in txt:
                suffix_elements.append(copy.deepcopy(tbl))

    # Extract layout prototypes from the master template body
    proto_morning = None
    proto_afternoon = None
    proto_separator = None
    proto_ismart = None
    proto_bddp = None
    proto_gvbm = None  # (subj_p, gvbm_p)
    proto_subject_styles: Dict[str, Any] = {}

    for idx in range(first_lesson_idx, end_limit):
        el = children[idx]
        if not isinstance(el, CT_P):
            continue
        txt = _para_text(el)
        if not txt:
            continue
        u = txt.upper()
        k = norm_key(txt)

        if proto_morning is None and k.startswith("buoi sang") and ("thu " in k or "ngay" in k):
            proto_morning = copy.deepcopy(el)
        elif proto_afternoon is None and k == "buoi chieu":
            proto_afternoon = copy.deepcopy(el)
        elif proto_separator is None and (
            (
                len(txt.strip()) >= 5
                and re.match(r"^[-_=─━═*~•★❖✿✦\s]{5,}$", txt.strip())
                and any(ch in txt for ch in "-_=─━═*~•★❖✿✦")
            )
            or (el.find(f".//{qn('w:pBdr')}") is not None and len(txt) < 10)
        ):
            proto_separator = copy.deepcopy(el)
        elif proto_ismart is None and k == "ismart":
            proto_ismart = copy.deepcopy(el)
        elif proto_bddp is None and "boi duong" in k and "phu dao" in k:
            proto_bddp = copy.deepcopy(el)
        elif proto_gvbm is None and k == "(gvbm)" and idx > first_lesson_idx:
            prev_el = children[idx - 1]
            if isinstance(prev_el, CT_P) and _para_text(prev_el):
                proto_gvbm = (copy.deepcopy(prev_el), copy.deepcopy(el))

        # Capture subject title prototypes from master template
        for key_label in (
            "CHÀO CỜ - HOẠT ĐỘNG TRẢI NGHIỆM",
            "HOẠT ĐỘNG TRẢI NGHIỆM",
            "HOẠT ĐỘNG TRẢI NGHIỆM LỚP",
            "TIẾNG VIỆT",
            "TOÁN",
            "KHOA HỌC",
            "LỊCH SỬ VÀ ĐỊA LÍ",
            "ĐẠO ĐỨC",
        ):
            if key_label not in proto_subject_styles and u == key_label:
                # Only use if not followed immediately by (GVBM)
                nxt = children[idx + 1] if idx + 1 < end_limit else None
                if not (isinstance(nxt, CT_P) and "GVBM" in _para_text(nxt).upper()):
                    proto_subject_styles[key_label] = copy.deepcopy(el)

    return {
        "tbl0_idx": tbl0_idx,
        "end_limit": end_limit,
        "between_elements": between_elements,
        "suffix_elements": suffix_elements,
        "proto_morning": proto_morning,
        "proto_afternoon": proto_afternoon,
        "proto_separator": proto_separator,
        "proto_ismart": proto_ismart,
        "proto_bddp": proto_bddp,
        "proto_gvbm": proto_gvbm,
        "proto_subject_styles": proto_subject_styles,
    }


def _populate_template_table_from_lbg(
    out_doc: docx.Document,
    tpl_tbl_el: Any,
    lbg_doc: docx.Document,
    lbg_tbl_el: Any,
    matches: List[MatchResult],
    fix_timetable_mismatches: bool,
) -> None:
    """
    Fill `1. File Tuần mẫu`'s Table 0 with Week N's Lịch báo giảng data while keeping
    100% of `1. File Tuần mẫu`'s table decoration (borders, shading, fonts, widths).
    """
    tpl_tbl = Table(tpl_tbl_el, out_doc)
    lbg_tbl = Table(lbg_tbl_el, lbg_doc)

    # Build match lookup by row index for optional fix_timetable_mismatches
    match_by_row = {m.slot.row_index: m for m in matches}

    def get_lbg_row_texts(r_idx: int) -> List[str]:
        row = lbg_tbl.rows[r_idx]
        vals = [c.text.strip() for c in row.cells]
        if fix_timetable_mismatches and r_idx in match_by_row:
            m = match_by_row[r_idx]
            if m.warning and m.matched_lesson and len(vals) > 4:
                vals[4] = m.matched_lesson.title
        return vals

    if len(tpl_tbl.rows) == len(lbg_tbl.rows):
        seen_tpl_tcs = set()
        for r_idx in range(1, len(tpl_tbl.rows)):
            lbg_vals = get_lbg_row_texts(r_idx)
            tpl_row = tpl_tbl.rows[r_idx]
            ncols = min(len(tpl_row.cells), len(lbg_vals))
            for c_idx in range(ncols):
                tpl_cell = tpl_row.cells[c_idx]
                tc = tpl_cell._tc
                if tc in seen_tpl_tcs:
                    continue
                seen_tpl_tcs.add(tc)
                _set_cell_text_preserving_style(tpl_cell, lbg_vals[c_idx])
        return

    # Row counts differ: preserve header row 0 and clone template data rows to fit LBG
    sample_tr = copy.deepcopy(tpl_tbl.rows[1]._tr) if len(tpl_tbl.rows) > 1 else None
    if sample_tr is None:
        return
    # Remove existing data rows from tpl_tbl
    for tr in list(tpl_tbl_el.findall(qn("w:tr")))[1:]:
        tpl_tbl_el.remove(tr)

    prev_day = None
    prev_sess = None
    for r_idx in range(1, len(lbg_tbl.rows)):
        lbg_vals = get_lbg_row_texts(r_idx)
        new_tr = copy.deepcopy(sample_tr)
        tpl_tbl_el.append(new_tr)
        new_row = Table(tpl_tbl_el, out_doc).rows[-1]
        for c_idx in range(min(len(new_row.cells), len(lbg_vals))):
            val = lbg_vals[c_idx]
            # Avoid repeating merged day/session labels cleanly if consecutive match
            if c_idx == 0:
                if val == prev_day:
                    val = ""
                else:
                    prev_day = val
            elif c_idx == 1:
                if val == prev_sess and lbg_vals[0] == prev_day:
                    pass
                prev_sess = val
            _set_cell_text_preserving_style(new_row.cells[c_idx], val)


def _normalize_lesson_header_for_week1_style(
    cloned_elements: List[Any],
    lesson: LessonBlock,
    target_doc: docx.Document,
    proto_subject_styles: Optional[Dict[str, Any]] = None,
) -> List[Any]:
    """
    Normalize the first few header paragraphs of a cloned lesson block so it
    matches the master template's style (preserving subject heading decoration from
    `1. File Tuần mẫu`, removing 'Thời gian thực hiện', etc.) without touching tables.
    """
    subject = lesson.subject
    out: List[Any] = []
    replaced_subject_title = False
    proto_subject_styles = proto_subject_styles or {}

    def make_subject_heading(label: str, italic_default: bool = False) -> Any:
        if label in proto_subject_styles:
            return copy.deepcopy(proto_subject_styles[label])
        # Try any other captured subject style from master template
        for fallback_lbl in ("TIẾNG VIỆT", "TOÁN", "KHOA HỌC", "HOẠT ĐỘNG TRẢI NGHIỆM"):
            if fallback_lbl in proto_subject_styles:
                p_el = copy.deepcopy(proto_subject_styles[fallback_lbl])
                _set_para_text_preserving_style(p_el, label)
                return p_el
        p = _add_styled_paragraph(
            target_doc,
            label,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bold=True,
            italic=italic_default,
            size_pt=13.0,
            color_hex="EE0000",
            space_before=2,
            space_after=0,
        )
        el_new = p._element
        target_doc.element.body.remove(el_new)
        return el_new

    for idx, el in enumerate(cloned_elements):
        if idx < 7 and isinstance(el, CT_P):
            txt = _para_text(el)
            u = txt.upper()
            # Drop 'Thời gian thực hiện: ...'
            if u.startswith("THỜI GIAN THỰC HIỆN"):
                continue
            # Drop standalone 'TUẦN 2' above Tiếng Việt
            if subject == "Tiếng Việt" and re.match(r"^TUẦN\s*\d+$", u):
                continue

            # Replace 'KẾ HOẠCH BÀI DẠY ...' (or 'TUẦN N' for HĐTN) with concise master-style subject title
            is_hdtn_top = (subject == "HĐTN" and re.match(r"^TUẦN\s*\d+$", u))
            if ("KẾ HOẠCH BÀI DẠY" in u or is_hdtn_top) and not replaced_subject_title:
                replaced_subject_title = True
                if subject == "HĐTN":
                    if lesson.sub_type == "SHDC":
                        new_title = "CHÀO CỜ - HOẠT ĐỘNG TRẢI NGHIỆM"
                    elif lesson.sub_type == "SHTT":
                        new_title = "HOẠT ĐỘNG TRẢI NGHIỆM LỚP"
                    else:
                        new_title = "HOẠT ĐỘNG TRẢI NGHIỆM"
                elif subject == "Tiếng Việt":
                    new_title = "TIẾNG VIỆT"
                elif subject == "Toán":
                    new_title = "TOÁN"
                elif subject == "Khoa học":
                    new_title = "KHOA HỌC"
                else:
                    new_title = subject.upper()

                out.append(make_subject_heading(new_title, italic_default=(subject == "HĐTN" and lesson.sub_type == "SHDC")))
                continue

            if subject == "Lịch sử - Địa lí" and not replaced_subject_title and (
                "LỊCH SỬ VÀ ĐỊA LÍ" in u or "LỊCH SỬ VÀ ĐỊA LÝ" in u
            ):
                replaced_subject_title = True
                out.append(make_subject_heading("LỊCH SỬ VÀ ĐỊA LÍ"))
                continue

            if subject == "Khoa học" and u.startswith("NGÀY THỰC HIỆN"):
                m = re.search(r"\(\s*TIẾT\s*\d+\s*\)", u)
                if m:
                    p = _add_styled_paragraph(
                        target_doc,
                        m.group(0),
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        bold=True,
                        italic=False,
                        size_pt=13.0,
                        space_before=0,
                        space_after=2,
                    )
                    el_new = p._element
                    target_doc.element.body.remove(el_new)
                    out.append(el_new)
                    continue

        out.append(el)

    if subject == "Đạo đức" and not replaced_subject_title:
        out.insert(0, make_subject_heading("ĐẠO ĐỨC"))

    return out


_SYMBOL_FONTS = {
    "wingdings",
    "wingdings 2",
    "wingdings 3",
    "webdings",
    "symbol",
    "marlett",
    "mt extra",
    "segoe ui symbol",
    "segoe ui emoji",
}


def apply_font_to_docx(doc: Any, font_name: str) -> None:
    """
    Apply a chosen system font across all non-symbol runs, paragraphs, styles,
    and headers/footers of a python-docx Document while preserving sizes, bold,
    italic, colors, and symbol glyphs.
    """
    font_clean = (font_name or "").strip()
    if not font_clean:
        return

    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    theme_attrs = ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme")

    def _set_rfonts_on_rpr(rpr):
        rf = rpr.find(qn("w:rFonts"))
        if rf is not None:
            for existing_attr in ("ascii", "hAnsi", "cs"):
                existing = (rf.get(f"{{{w_ns}}}{existing_attr}") or "").strip().lower()
                if existing in _SYMBOL_FONTS:
                    return
        else:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for t_attr in theme_attrs:
            rf.attrib.pop(f"{{{w_ns}}}{t_attr}", None)
        for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
            rf.set(qn(f"w:{attr}"), font_clean)

    def _walk_container(container_el):
        if container_el is None:
            return
        for r in container_el.findall(f".//{{{w_ns}}}r"):
            rpr = r.find(f"{{{w_ns}}}rPr")
            if rpr is None:
                rpr = OxmlElement("w:rPr")
                r.insert(0, rpr)
            _set_rfonts_on_rpr(rpr)
        for ppr in container_el.findall(f".//{{{w_ns}}}pPr"):
            rpr = ppr.find(f"{{{w_ns}}}rPr")
            if rpr is not None:
                _set_rfonts_on_rpr(rpr)

    _walk_container(doc.element.body)

    visited_hf = set()
    for sec in doc.sections:
        for hf in (
            sec.header,
            sec.first_page_header,
            sec.even_page_header,
            sec.footer,
            sec.first_page_footer,
            sec.even_page_footer,
        ):
            if hf is None or hf._element in visited_hf:
                continue
            visited_hf.add(hf._element)
            _walk_container(hf._element)

    if getattr(doc, "styles", None) is not None and getattr(doc.styles, "element", None) is not None:
        for rpr in doc.styles.element.findall(f".//{{{w_ns}}}rPr"):
            _set_rfonts_on_rpr(rpr)


# ---------------------------------------------------------------------------
# Master Week Builder
# ---------------------------------------------------------------------------

def build_weekly_docx(
    template_week1_path: str,
    lbg_week_path: str,
    subject_files: List[str],
    output_path: str,
    include_dao_duc_even_if_gvbm: bool = False,
    normalize_headers: bool = True,
    include_appendix: bool = True,
    fix_timetable_mismatches: bool = False,
    font_name: str = "",
) -> Dict[str, Any]:
    """
    Build a complete weekly Word document using `1. File Tuần mẫu (.docx)` as the
    master layout & decoration template (headers, footers, page borders, banners,
    Table 0 styling, day headers, separators, GVBM placeholders, closing/signature
    blocks) populated with Week N's Lịch báo giảng data and subject lesson plans.
    """
    week_title, year, slots, lbg_doc = parse_lich_bao_giang(lbg_week_path)

    # Extract lessons from all provided subject files
    lessons_by_subject: Dict[str, List[LessonBlock]] = {}
    appendices_by_subject: Dict[str, LessonBlock] = {}
    for path in subject_files:
        if not os.path.exists(path):
            continue
        lessons, app_blk = extract_lessons_from_docx(path)
        for lb in lessons:
            lessons_by_subject.setdefault(lb.subject, []).append(lb)
        if app_blk:
            appendices_by_subject[app_blk.subject] = app_blk

    matches = match_timetable_to_lessons(
        slots,
        lessons_by_subject,
        include_dao_duc_even_if_gvbm=include_dao_duc_even_if_gvbm,
    )

    # Start directly from `1. File Tuần mẫu (.docx)` so ALL page setup, headers/footers,
    # borders, theme, styles, pre-table banners, and Table 0 decoration stay intact!
    out_doc = docx.Document(template_week1_path)
    cloner = DocxCloner(out_doc)
    tpl_parts = _extract_master_template_elements(out_doc)

    body = out_doc.element.body
    sect_pr = body.find(qn("w:sectPr"))

    # If the template has an earlier section (e.g. sections[0] holds headers/footers/pgBorders),
    # copy them onto the final sect_pr before stripping middle paragraphs so decoration is never lost!
    if sect_pr is not None and len(out_doc.sections) > 1:
        s0_pr = out_doc.sections[0]._sectPr
        if s0_pr is not sect_pr:
            # Copy headerReference / footerReference if sect_pr doesn't have its own
            has_hdr = sect_pr.find(qn("w:headerReference")) is not None
            has_ftr = sect_pr.find(qn("w:footerReference")) is not None
            insert_pos = 0
            for child in list(s0_pr):
                tag_local = child.tag.split("}")[-1]
                if tag_local == "headerReference" and not has_hdr:
                    sect_pr.insert(insert_pos, copy.deepcopy(child))
                    insert_pos += 1
                elif tag_local == "footerReference" and not has_ftr:
                    sect_pr.insert(insert_pos, copy.deepcopy(child))
                    insert_pos += 1
            if sect_pr.find(qn("w:pgBorders")) is None and s0_pr.find(qn("w:pgBorders")) is not None:
                pg_mar = sect_pr.find(qn("w:pgMar"))
                bdr_copy = copy.deepcopy(s0_pr.find(qn("w:pgBorders")))
                if pg_mar is not None:
                    pg_mar.addnext(bdr_copy)
                else:
                    sect_pr.append(bdr_copy)
            if sect_pr.find(qn("w:titlePg")) is None and s0_pr.find(qn("w:titlePg")) is not None:
                sect_pr.append(copy.deepcopy(s0_pr.find(qn("w:titlePg"))))

    def append_el(el: Any):
        if sect_pr is not None:
            sect_pr.addprevious(el)
        else:
            body.append(el)

    tbl0_idx = tpl_parts["tbl0_idx"]
    children = list(body)
    target_week = _extract_week_number(week_title, lbg_doc, lbg_week_path)

    # Update week numbers in all page headers & footers (e.g. 'Kế hoạch bài dạy tuần 1' -> 'tuần 2')
    if target_week is not None:
        visited_hf = set()
        for sec in out_doc.sections:
            for hf in (
                sec.header,
                sec.first_page_header,
                sec.even_page_header,
                sec.footer,
                sec.first_page_footer,
                sec.even_page_footer,
            ):
                if hf is None or hf._element in visited_hf:
                    continue
                visited_hf.add(hf._element)
                _replace_week_number_in_xml(hf._element, target_week)

    # 1. Keep prefix (banners + week title + Table 0) in place, updating ONLY text data from LBG
    if tbl0_idx is not None:
        # Update week title paragraph(s) / banner before Table 0 while preserving exact styling
        updated_main_title = False
        for idx in range(tbl0_idx):
            el = children[idx]
            if isinstance(el, CT_P):
                u = _para_text(el).upper()
                if "TUẦN" in u:
                    if week_title and not updated_main_title:
                        _set_para_text_preserving_style(el, week_title)
                        updated_main_title = True
                    elif target_week is not None:
                        _replace_week_number_in_xml(el, target_week)
            elif isinstance(el, CT_Tbl) and target_week is not None:
                _replace_week_number_in_xml(el, target_week)

        # Update master Table 0 with LBG data, keeping master Table 0 decoration 100%
        lbg_tbl_obj, _ = _find_lbg_table_and_cols(lbg_doc)
        lbg_tbl_el = lbg_tbl_obj._tbl if lbg_tbl_obj is not None else None
        if lbg_tbl_el is not None:
            _populate_template_table_from_lbg(
                out_doc,
                children[tbl0_idx],
                lbg_doc,
                lbg_tbl_el,
                matches,
                fix_timetable_mismatches,
            )

        # Remove elements AFTER Table 0 up to sectPr
        for child in children[tbl0_idx + 1 :]:
            if child is not sect_pr:
                body.remove(child)
    else:
        # Master file had no Table 0: clear body and clone LBG header+table
        for child in children:
            if child is not sect_pr:
                body.remove(child)
        for child in lbg_doc.element.body:
            if isinstance(child, CT_P) and _para_text(child):
                append_el(cloner.clone(lbg_doc, child))
                break
        for child in lbg_doc.element.body:
            if isinstance(child, CT_Tbl):
                append_el(cloner.clone(lbg_doc, child))
                break

    # Restore any decorative elements that were between Table 0 and first lesson, plus page break
    if tpl_parts["between_elements"]:
        for bel in tpl_parts["between_elements"]:
            append_el(_clone_proto(bel, cloner))
    _add_page_break(out_doc)

    # Helper functions using master template's cloned prototypes
    def emit_morning(full_date: str):
        if tpl_parts["proto_morning"] is not None:
            append_el(_update_morning_header_from_proto(tpl_parts["proto_morning"], full_date))
        else:
            _add_day_morning_header(out_doc, full_date)

    def emit_afternoon():
        if tpl_parts["proto_afternoon"] is not None:
            append_el(_clone_proto(tpl_parts["proto_afternoon"], cloner))
        else:
            _add_afternoon_header(out_doc)

    def emit_separator():
        if tpl_parts["proto_separator"] is not None:
            append_el(_clone_proto(tpl_parts["proto_separator"], cloner))
        else:
            _add_separator(out_doc)

    def emit_placeholder(slot: TimetableSlot):
        if slot.slot_type == "ismart" and tpl_parts["proto_ismart"] is not None:
            append_el(_clone_proto(tpl_parts["proto_ismart"], cloner))
        elif slot.slot_type == "stem" and tpl_parts["proto_ismart"] is not None:
            stem_p = _clone_proto(tpl_parts["proto_ismart"], cloner)
            _set_para_text_preserving_style(stem_p, "STEM")
            append_el(stem_p)
        elif slot.slot_type == "bddp" and tpl_parts["proto_bddp"] is not None:
            append_el(_clone_proto(tpl_parts["proto_bddp"], cloner))
        elif slot.slot_type == "gvbm" and tpl_parts["proto_gvbm"] is not None:
            p_subj, p_gvbm = tpl_parts["proto_gvbm"]
            subj_cloned = _clone_proto(p_subj, cloner)
            subj_upper = slot.subject_raw.upper() if slot.subject_raw else slot.subject.upper()
            _set_para_text_preserving_style(subj_cloned, subj_upper)
            append_el(subj_cloned)
            append_el(_clone_proto(p_gvbm, cloner))
        else:
            _add_placeholder(out_doc, slot)

    # Determine which subjects already had their last lesson so we know when to place appendix
    last_match_idx_by_subject: Dict[str, int] = {}
    for i, m in enumerate(matches):
        if m.action == "insert_lesson" and m.matched_lesson:
            last_match_idx_by_subject[m.matched_lesson.subject] = i

    current_day: Optional[Tuple[int, str]] = None
    current_session: Optional[str] = None
    first_item_in_day = True

    for i, m in enumerate(matches):
        slot = m.slot
        if m.action == "merged_prev":
            continue

        day_key = (slot.day_order, slot.date_label)
        if day_key != current_day:
            if current_day is not None:
                emit_separator()
            current_day = day_key
            current_session = slot.session
            first_item_in_day = True
            _, _, _, full_date = parse_day_and_date(slot.day_raw, year)
            emit_morning(full_date)
        elif slot.session != current_session:
            emit_separator()
            current_session = slot.session
            if slot.session == "Chiều":
                emit_afternoon()
            first_item_in_day = True

        if not first_item_in_day:
            emit_separator()
        first_item_in_day = False

        if m.action in ("ismart", "stem", "bddp", "gvbm"):
            emit_placeholder(slot)
        elif m.action == "insert_lesson" and m.matched_lesson is not None:
            lb = m.matched_lesson
            cloned_els = [cloner.clone(lb.source_doc, el) for el in lb.elements]
            if normalize_headers:
                cloned_els = _normalize_lesson_header_for_week1_style(
                    cloned_els,
                    lb,
                    out_doc,
                    proto_subject_styles=tpl_parts["proto_subject_styles"],
                )
            for el in cloned_els:
                append_el(el)

            # Attach appendix (e.g. Phiếu học tập Khoa học) after the last lesson of that subject
            if (
                include_appendix
                and last_match_idx_by_subject.get(lb.subject) == i
                and lb.subject in appendices_by_subject
            ):
                app_blk = appendices_by_subject[lb.subject]
                _add_page_break(out_doc)
                for el in app_blk.elements:
                    append_el(cloner.clone(app_blk.source_doc, el))
        else:
            # Missing placeholder
            _add_styled_paragraph(
                out_doc,
                f"[{slot.subject.upper()} - CHƯA CÓ BÀI GIẢNG: {slot.lesson_raw}]",
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bold=True,
                color_hex="CC0000",
                size_pt=12.0,
            )

    # Append closing/signature block preserved verbatim from `1. File Tuần mẫu`
    if tpl_parts["suffix_elements"]:
        _add_styled_paragraph(out_doc, "", size_pt=10.0)
        for sel in tpl_parts["suffix_elements"]:
            append_el(_clone_proto(sel, cloner))

    if font_name:
        apply_font_to_docx(out_doc, font_name)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    out_doc.save(output_path)

    return {
        "week_title": week_title,
        "output_path": output_path,
        "total_slots": len(slots),
        "inserted_lessons": sum(1 for m in matches if m.action == "insert_lesson"),
        "merged_slots": sum(1 for m in matches if m.action == "merged_prev"),
        "placeholders": sum(1 for m in matches if m.action in ("gvbm", "ismart", "bddp")),
        "missing": sum(1 for m in matches if m.action == "missing"),
        "matches": [
            {
                "row": m.slot.row_index,
                "day": f"{m.slot.day_name} ({m.slot.date_label})",
                "session": m.slot.session,
                "period": m.slot.period,
                "subject": m.slot.subject_raw,
                "tkb_lesson": m.slot.lesson_raw,
                "action": m.action,
                "matched_title": m.matched_lesson.title if m.matched_lesson else "",
                "warning": m.warning,
            }
            for m in matches
        ],
    }
