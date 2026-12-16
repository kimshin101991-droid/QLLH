# -*- coding: utf-8 -*-
"""
Invitation Letter Generator (Làm Thư Mời):
Reads a Word invitation template (.docx, supporting 1 or 2 invitation cards per page
with borders & corner images preserved intact) and an Excel student roster (.xlsx),
then fills & generates a multi-page Word document for all students.
"""

import copy
import datetime
import math
import os
import re
import unicodedata
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import openpyxl

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
WP_NS = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
PIC_NS = "{http://schemas.openxmlformats.org/drawingml/2006/picture}"


def _strip_accents_lower(text: str) -> str:
    if not text:
        return ""
    s = unicodedata.normalize("NFD", str(text))
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D").lower().strip()


def _format_cell_value(val) -> str:
    if val is None:
        return ""
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%d/%m/%Y")
    return str(val).strip()


def parse_student_list_excel(excel_path: str) -> Dict:
    """
    Parse an Excel student list (.xlsx).
    Auto-detects class name from title rows (e.g. 'DANH SÁCH HỌC SINH LỚP 4.2')
    and locates the header row containing 'Họ tên' / 'Họ và tên'.
    """
    if not excel_path or not os.path.exists(excel_path):
        raise FileNotFoundError(f"Không tìm thấy file Excel: {excel_path}")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    detected_class = ""
    detected_year = ""
    header_row_idx: Optional[int] = None
    col_map: Dict[str, int] = {}

    max_scan_rows = min(ws.max_row or 0, 20)
    for r in range(1, max_scan_rows + 1):
        row_vals = [_format_cell_value(ws.cell(r, c).value) for c in range(1, (ws.max_column or 1) + 1)]
        joined = " ".join(v for v in row_vals if v)
        if not joined:
            continue

        if not detected_class:
            m_cls = re.search(r"lớp\s*[:\-]?\s*([A-Za-z0-9]+(?:[.\-/][A-Za-z0-9]+)*)", joined, re.IGNORECASE)
            if m_cls:
                detected_class = m_cls.group(1).strip()

        if not detected_year:
            m_yr = re.search(r"năm\s*học\s*[:\-]?\s*([0-9]{4}\s*[-–]\s*[0-9]{4})", joined, re.IGNORECASE)
            if m_yr:
                detected_year = m_yr.group(1).strip()

        # Check if this row is the student table header
        norm_cells = [_strip_accents_lower(v) for v in row_vals]
        has_name_col = any(
            c in ("ho ten", "ho va ten", "ten hoc sinh", "ho va ten hoc sinh", "hoc sinh")
            or "ho ten" in c
            or "ho va ten" in c
            for c in norm_cells
        )
        if has_name_col:
            header_row_idx = r
            for idx, nc in enumerate(norm_cells, start=1):
                if not nc:
                    continue
                if "stt" in nc or nc in ("tt", "so tt"):
                    col_map.setdefault("stt", idx)
                elif "ho ten" in nc or "ho va ten" in nc or nc in ("ten hoc sinh", "hoc sinh"):
                    col_map.setdefault("name", idx)
                elif "ngay sinh" in nc or "nam sinh" in nc:
                    col_map.setdefault("dob", idx)
                elif "gioi tinh" in nc or nc in ("nu", "nam/nu", "phai"):
                    col_map.setdefault("gender", idx)
                elif nc == "lop" or "lop" in nc:
                    col_map.setdefault("class_name", idx)
                elif "dia chi" in nc or "noi o" in nc or "cho o" in nc or "thuong tru" in nc:
                    col_map.setdefault("address", idx)
                elif "ghi chu" in nc:
                    col_map.setdefault("note", idx)
            break

    if header_row_idx is None or "name" not in col_map:
        wb.close()
        raise ValueError("Không tìm thấy cột 'Họ tên' / 'Họ và tên' trong file Excel.")

    students: List[Dict] = []
    name_col = col_map["name"]
    for r in range(header_row_idx + 1, (ws.max_row or 0) + 1):
        raw_name = _format_cell_value(ws.cell(r, name_col).value)
        if not raw_name:
            continue
        norm_name = _strip_accents_lower(raw_name)
        if norm_name.startswith(("tong cong", "tong so", "cong:", "nguoi lap", "hieu truong", "giao vien")):
            continue

        stt_val = _format_cell_value(ws.cell(r, col_map["stt"]).value) if "stt" in col_map else str(len(students) + 1)
        if not stt_val:
            stt_val = str(len(students) + 1)
        dob_val = _format_cell_value(ws.cell(r, col_map["dob"]).value) if "dob" in col_map else ""
        gender_val = _format_cell_value(ws.cell(r, col_map["gender"]).value) if "gender" in col_map else ""
        cls_val = _format_cell_value(ws.cell(r, col_map["class_name"]).value) if "class_name" in col_map else detected_class
        addr_val = _format_cell_value(ws.cell(r, col_map["address"]).value) if "address" in col_map else ""
        note_val = _format_cell_value(ws.cell(r, col_map["note"]).value) if "note" in col_map else ""

        students.append(
            {
                "stt": stt_val,
                "name": raw_name,
                "dob": dob_val,
                "gender": gender_val,
                "class_name": cls_val or detected_class,
                "address": addr_val,
                "note": note_val,
            }
        )

    wb.close()
    return {
        "class_name": detected_class,
        "school_year": detected_year,
        "sheet_name": ws.title,
        "students": students,
    }


def _elem_text(el) -> str:
    return "".join(t.text or "" for t in el.findall(f".//{W_NS}t")).strip()


def _has_visual_anchor(el) -> bool:
    return bool(el.findall(f".//{W_NS}drawing") or el.findall(f".//{W_NS}pict"))


def _find_invitation_cards(body_elements: List) -> List[List]:
    """
    Split the template body (excluding sectPr) into individual invitation card slices.
    Cleanly strips trailing junk/blank pages after the last card.
    """
    non_sect = [el for el in body_elements if not el.tag.endswith("}sectPr")]
    if not non_sect:
        return []

    # Locate 'THƯ MỜI' / 'GIẤY MỜI' title elements
    title_indices: List[int] = []
    for idx, el in enumerate(non_sect):
        norm = _strip_accents_lower(_elem_text(el))
        if norm in ("thu moi", "giay moi") or ("thu moi" in norm and len(norm) <= 20):
            title_indices.append(idx)

    if not title_indices:
        # Fallback: treat whole non-empty body up to last non-empty element as 1 card
        last_idx = len(non_sect) - 1
        while last_idx > 0 and not _elem_text(non_sect[last_idx]) and not _has_visual_anchor(non_sect[last_idx]):
            last_idx -= 1
        return [non_sect[: last_idx + 1]]

    # Determine start index of each card (looking backward for table header & border drawing)
    card_starts: List[int] = [0]
    for k in range(1, len(title_indices)):
        t_idx = title_indices[k]
        start = t_idx
        # Walk backwards up to 8 elements to find the card's header <w:tbl> and floating border <w:drawing>
        scan_limit = max(title_indices[k - 1] + 1, t_idx - 8)
        found_tbl = None
        for j in range(t_idx - 1, scan_limit - 1, -1):
            if non_sect[j].tag.endswith("}tbl"):
                found_tbl = j
                break
        if found_tbl is not None:
            start = found_tbl
            # Check immediately preceding 1-2 paragraphs for a floating border drawing
            for j in range(found_tbl - 1, max(title_indices[k - 1], found_tbl - 3), -1):
                if _has_visual_anchor(non_sect[j]) and not _elem_text(non_sect[j]):
                    start = j
                    break
        card_starts.append(start)

    # Determine end index of last card cleanly (at signature line, trimming stray trailing dots/blank page)
    last_title = title_indices[-1]
    last_end = last_title
    for j in range(last_title + 1, len(non_sect)):
        txt = _elem_text(non_sect[j])
        norm = _strip_accents_lower(txt)
        if not txt and not _has_visual_anchor(non_sect[j]):
            continue
        # Stop before any stray trailing dotted placeholder or empty trailing table after signature
        if non_sect[j].tag.endswith("}tbl") and not txt and not _has_visual_anchor(non_sect[j]):
            break
        if re.fullmatch(r"[….\s]+", txt) and j > last_title + 6:
            break
        last_end = j

    cards: List[List] = []
    for k, st in enumerate(card_starts):
        en = card_starts[k + 1] if k + 1 < len(card_starts) else (last_end + 1)
        cards.append(non_sect[st:en])
    return cards


def _replace_para_span(
    p_el,
    pattern: str,
    repl_fn,
    bold_inserted: bool = False,
    insert_font: str = "",
    flags: int = re.IGNORECASE,
) -> bool:
    """
    Replace regex matches across <w:t> elements inside a paragraph <w:p> while preserving
    each run's formatting. When bold_inserted or insert_font is set, isolates the
    inserted replacement into its own <w:r> run so surrounding text (like 'Phụ huynh em:'
    and 'Lớp:') keeps the template's exact original formatting & font.
    """
    t_elems = p_el.findall(f".//{W_NS}t")
    if not t_elems:
        return False

    spans: List[Tuple[int, int, object]] = []
    pos = 0
    full_parts: List[str] = []
    for t in t_elems:
        txt = t.text or ""
        spans.append((pos, pos + len(txt), t))
        full_parts.append(txt)
        pos += len(txt)

    full = "".join(full_parts)
    matches = list(re.finditer(pattern, full, flags))
    if not matches:
        return False

    # Apply matches from right to left so earlier character offsets remain valid
    for m in reversed(matches):
        replacement = repl_fn(m)
        if replacement is None:
            continue
        m_start, m_end = m.start(), m.end()
        replaced = False
        for s_start, s_end, t in spans:
            if s_end <= m_start or s_start >= m_end:
                continue
            txt = t.text or ""
            ov_start = max(0, m_start - s_start)
            ov_end = min(len(txt), m_end - s_start)
            if not replaced:
                parent_run = t.getparent()
                if parent_run is not None and parent_run.tag == f"{W_NS}r" and (bold_inserted or insert_font or "\t" in replacement):
                    prefix = txt[:ov_start]
                    suffix = txt[ov_end:]
                    has_tab = replacement.endswith("\t")
                    ins_text = replacement[:-1] if has_tab else replacement

                    # 1. Keep untouched prefix on original run
                    t.text = prefix
                    if prefix.startswith(" ") or prefix.endswith(" "):
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

                    # 2. Dedicated run strictly for the inserted value (e.g. student name)
                    ins_run = copy.deepcopy(parent_run)
                    for old_t in ins_run.findall(f"{W_NS}t"):
                        ins_run.remove(old_t)
                    new_t = OxmlElement("w:t")
                    new_t.text = ins_text
                    if ins_text.startswith(" ") or ins_text.endswith(" "):
                        new_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    ins_run.append(new_t)

                    rpr = ins_run.find(f"{W_NS}rPr")
                    if rpr is None:
                        rpr = OxmlElement("w:rPr")
                        ins_run.insert(0, rpr)
                    if bold_inserted and rpr.find(f"{W_NS}b") is None:
                        rpr.append(OxmlElement("w:b"))
                    if insert_font:
                        rf = rpr.find(qn("w:rFonts"))
                        if rf is None:
                            rf = OxmlElement("w:rFonts")
                            rpr.insert(0, rf)
                        for ta in ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme"):
                            rf.attrib.pop(f"{W_NS}{ta}", None)
                        for fa in ("ascii", "hAnsi", "cs", "eastAsia"):
                            rf.set(qn(f"w:{fa}"), insert_font)

                    parent_run.addnext(ins_run)
                    anchor_run = ins_run

                    # 3. Real Word <w:tab/> + untouched suffix run preserving template formatting
                    if has_tab or suffix:
                        suf_run = copy.deepcopy(parent_run)
                        for old_t in suf_run.findall(f"{W_NS}t"):
                            suf_run.remove(old_t)
                        if has_tab:
                            suf_run.append(OxmlElement("w:tab"))
                        if suffix:
                            suf_t = OxmlElement("w:t")
                            suf_t.text = suffix
                            if suffix.startswith(" ") or suffix.endswith(" "):
                                suf_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                            suf_run.append(suf_t)
                        anchor_run.addnext(suf_run)
                else:
                    new_txt = txt[:ov_start] + replacement + txt[ov_end:]
                    t.text = new_txt
                    if new_txt.startswith(" ") or new_txt.endswith(" "):
                        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                replaced = True
            else:
                new_txt = txt[:ov_start] + txt[ov_end:]
                t.text = new_txt
    return True


def _format_date_part(val: str) -> str:
    v = (val or "").strip()
    return "" if (not v or v == "...") else v


def _fill_card_elements(
    card_elements: List,
    student: Dict,
    default_class: str,
    meeting_hour: str = "",
    meeting_minute: str = "",
    meeting_day: str = "",
    meeting_month: str = "",
    meeting_year: str = "",
    meeting_weekday: str = "",
    issue_day: str = "",
    issue_month: str = "",
    issue_year: str = "",
    school_year: str = "",
    default_address: str = "",
    bold_name: bool = True,
    student_font_name: str = "",
):
    cls_val = (student.get("class_name") or default_class or "").strip()
    stu_name = (student.get("name") or "").strip()
    addr_val = (student.get("address") or default_address or "").strip()
    sy_val = _format_date_part(school_year)

    m_hr = _format_date_part(meeting_hour)
    m_min = _format_date_part(meeting_minute)
    m_d = _format_date_part(meeting_day)
    m_m = _format_date_part(meeting_month)
    m_y = _format_date_part(meeting_year)
    m_wd = (meeting_weekday or "").strip()
    if m_wd.lower() in ("theo mẫu", "tự động", ""):
        m_wd = ""

    i_d = _format_date_part(issue_day)
    i_m = _format_date_part(issue_month)
    i_y = _format_date_part(issue_year)

    all_paras = []
    for el in card_elements:
        if el.tag == f"{W_NS}p":
            all_paras.append(el)
        else:
            all_paras.extend(el.findall(f".//{W_NS}p"))

    for p in all_paras:
        txt = _elem_text(p)
        if not txt:
            continue

        # 0. Header dateline inside table: 'Thủ Dầu Một, ngày … tháng … năm …'
        if (i_d or i_m or i_y) and not re.search(r"Thời\s+gian\s*:", txt, re.IGNORECASE):
            if re.search(r"ngày\s*[….\.\d]+\s*tháng\s*[….\.\d]+\s*năm\s*[….\.\d]+", txt, re.IGNORECASE):
                dd = i_d or "…"
                mm = i_m or "…"
                yy = i_y or "…"
                _replace_para_span(
                    p,
                    r"ngày\s*[….\.\d]+\s*tháng\s*[….\.\d]+\s*năm\s*[….\.\d]+",
                    lambda m, d=dd, mo=mm, y=yy: f"ngày {d} tháng {mo} năm {y}",
                )

        # 1. 'GIÁO VIÊN CHỦ NHIỆM LỚP …… TRƯỜNG ...' & 'Địa điểm: Lớp ….. Trường ...'
        if cls_val:
            _replace_para_span(
                p,
                r"(LỚP\s*)[….\.]{2,}",
                lambda m: m.group(1) + cls_val,
                flags=0,
            )
            _replace_para_span(
                p,
                r"(Địa\s*điểm\s*:\s*Lớp\s*)[….\.]{2,}",
                lambda m: m.group(1) + cls_val,
            )

        # 2. 'Phụ huynh em: ……………………………………………… Lớp: ………'
        if stu_name and re.search(r"Phụ\s+huynh\s+em\s*:", txt, re.IGNORECASE):
            has_lop_same_line = bool(re.search(r"Lớp\s*:", txt, re.IGNORECASE))
            if has_lop_same_line:
                ppr = p.find(f"{W_NS}pPr")
                if ppr is None:
                    ppr = OxmlElement("w:pPr")
                    p.insert(0, ppr)
                tabs = ppr.find(f"{W_NS}tabs")
                if tabs is None:
                    tabs = OxmlElement("w:tabs")
                    ppr.append(tabs)
                tab_def = OxmlElement("w:tab")
                tab_def.set(qn("w:val"), "left")
                tab_def.set(qn("w:pos"), "7056")
                tabs.append(tab_def)
            _replace_para_span(
                p,
                r"(?<=Phụ huynh em:)\s*[….\.]{2,}\s*",
                lambda m, sn=stu_name, ht=has_lop_same_line: (f" {sn}\t" if ht else f" {sn}"),
                bold_inserted=bold_name,
                insert_font=student_font_name.strip(),
            )
        if cls_val and re.search(r"Lớp\s*:", txt, re.IGNORECASE):
            _replace_para_span(
                p,
                r"(?<=Lớp:)\s*[….\.]{2,}",
                lambda m: " " + cls_val,
            )

        # 2b. 'Vui lòng tới: Dự buổi họp ... Năm học…….'
        if sy_val and re.search(r"Năm\s+học", txt, re.IGNORECASE):
            if not _replace_para_span(
                p,
                r"(Năm\s+học)\s*[….\.]{2,}",
                lambda m, sy=sy_val: f"{m.group(1)} {sy}",
            ):
                _replace_para_span(
                    p,
                    r"(Năm\s+học)\s*[0-9]{4}\s*[-–]\s*[0-9]{4}",
                    lambda m, sy=sy_val: f"{m.group(1)} {sy}",
                )

        # 3. 'Thời gian: … giờ … phút, ngày … tháng … năm … (Chủ nhật)'
        if re.search(r"Thời\s+gian\s*:", txt, re.IGNORECASE):
            if m_hr or m_min:
                hh = m_hr or "…"
                mn = m_min or "…"
                _replace_para_span(
                    p,
                    r"[….\.\d]+\s*giờ\s*[….\.\d]+\s*phút",
                    lambda m, h=hh, mn_=mn: f"{h} giờ {mn_} phút",
                )
            if m_d or m_m or m_y:
                md = m_d or "…"
                mm = m_m or "…"
                my = m_y or "…"
                _replace_para_span(
                    p,
                    r"ngày\s*[….\.\d]+\s*tháng\s*[….\.\d]+\s*năm\s*[….\.\d]+",
                    lambda m, d=md, mo=mm, y=my: f"ngày {d} tháng {mo} năm {y}",
                )
            if m_wd:
                _replace_para_span(
                    p,
                    r"\(\s*(?:Chủ\s*nhật|Thứ\s*[^)]+)\s*\)",
                    lambda m, wd=m_wd: f"({wd})",
                )

        # 4. 'Địa chỉ: ……………………., phường Thủ Dầu Một, TP Hồ Chí Minh'
        if addr_val and re.search(r"Địa\s+chỉ\s*:", txt, re.IGNORECASE):
            _replace_para_span(
                p,
                r"(?<=Địa chỉ:)\s*[….\.]{2,}",
                lambda m, a=addr_val: f" {a}",
            )


def _set_page_break_before(el):
    """Ensure the first paragraph of a cloned page starts on a fresh page cleanly."""
    target_p = el if el.tag == f"{W_NS}p" else el.find(f".//{W_NS}p")
    if target_p is None:
        return
    ppr = target_p.find(f"{W_NS}pPr")
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        target_p.insert(0, ppr)
    if ppr.find(f"{W_NS}pageBreakBefore") is None:
        ppr.append(OxmlElement("w:pageBreakBefore"))


def _deduplicate_drawing_ids(body_el):
    """Assign globally unique wp:docPr and pic:cNvPr IDs across all cloned invitation pages."""
    next_id = 1
    for doc_pr in body_el.findall(f".//{WP_NS}docPr"):
        doc_pr.set("id", str(next_id))
        doc_pr.set("name", f"Picture {next_id}")
        next_id += 1
    for cnv in body_el.findall(f".//{PIC_NS}cNvPr"):
        cnv.set("id", str(next_id))
        next_id += 1


def build_invitations_docx(
    template_path: str,
    excel_path: str,
    output_path: str,
    class_override: str = "",
    meeting_hour: str = "",
    meeting_minute: str = "",
    meeting_day: str = "",
    meeting_month: str = "",
    meeting_year: str = "",
    meeting_weekday: str = "",
    issue_day: str = "",
    issue_month: str = "",
    issue_year: str = "",
    school_year: str = "",
    address_override: str = "",
    bold_name: bool = True,
    font_name: str = "",
) -> Dict:
    """
    Generate the complete multi-page Word document of personalized invitation letters
    from a Word template (.docx) and Excel student list (.xlsx).
    """
    if not template_path or not os.path.exists(template_path):
        raise FileNotFoundError(f"Không tìm thấy file mẫu Thư mời: {template_path}")

    parsed = parse_student_list_excel(excel_path)
    students = parsed["students"]
    if not students:
        raise ValueError("Danh sách học sinh trong file Excel đang trống.")

    default_class = (class_override or parsed["class_name"] or "").strip()
    if (school_year or "").strip() == "...":
        default_sy = ""
    else:
        default_sy = _format_date_part(school_year) or re.sub(r"\s*[-–]\s*", "-", parsed.get("school_year", "")).strip()

    doc = Document(template_path)
    body = doc.element.body
    sect_pr = body.find(f"{W_NS}sectPr")
    orig_children = list(body)

    card_templates = _find_invitation_cards(orig_children)
    if not card_templates:
        raise ValueError("Không nhận diện được mẫu Thư mời trong file Word đã chọn.")

    cards_per_page = len(card_templates)
    total_pages = math.ceil(len(students) / cards_per_page)

    # Clear original body elements (keep sectPr at the end)
    for child in orig_children:
        if child is not sect_pr:
            body.remove(child)

    def _insert_el(el):
        if sect_pr is not None:
            sect_pr.addprevious(el)
        else:
            body.append(el)

    filled_count = 0
    for page_idx in range(total_pages):
        for slot_idx in range(cards_per_page):
            stu_idx = page_idx * cards_per_page + slot_idx
            if stu_idx >= len(students):
                # Odd student count on last page: skip unused second card cleanly
                break
            student = students[stu_idx]
            cloned = [copy.deepcopy(el) for el in card_templates[slot_idx]]
            if page_idx > 0 and slot_idx == 0 and cloned:
                _set_page_break_before(cloned[0])

            _fill_card_elements(
                cloned,
                student=student,
                default_class=default_class,
                meeting_hour=meeting_hour,
                meeting_minute=meeting_minute,
                meeting_day=meeting_day,
                meeting_month=meeting_month,
                meeting_year=meeting_year,
                meeting_weekday=meeting_weekday,
                issue_day=issue_day,
                issue_month=issue_month,
                issue_year=issue_year,
                school_year=default_sy,
                default_address=address_override,
                bold_name=bold_name,
                student_font_name=font_name,
            )
            for el in cloned:
                _insert_el(el)
            filled_count += 1

    _deduplicate_drawing_ids(body)

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    doc.save(output_path)

    return {
        "total_students": filled_count,
        "total_pages": total_pages,
        "cards_per_page": cards_per_page,
        "class_name": default_class,
        "school_year": parsed["school_year"],
        "output_path": os.path.abspath(output_path),
        "students": students,
    }
