from __future__ import annotations

import os
import random
import re
from copy import deepcopy
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

FONT_KEEP_TEMPLATE = "(Giữ nguyên font mẫu)"

_RE_QUESTION_PRIMARY = re.compile(
    r"^\s*(Câu|Bài)\s+(\d+)\s*([\.:\)\-]?)(.*)$",
    re.IGNORECASE | re.DOTALL,
)
_RE_QUESTION_FALLBACK = re.compile(
    r"^\s*(\d+)\s*([\.\)])\s+(.+)$",
    re.DOTALL,
)
_RE_SECTION_PHAN = re.compile(
    r"^\s*(PHẦN|Phần)\s+([IVXLC\dA-Z]+)([\.:\)]?)(.*)$",
    re.DOTALL,
)
_RE_SECTION_ROMAN = re.compile(
    r"^\s*(I|II|III|IV|V|VI|VII|VIII|IX|X)\s*([\.\:\)])\s+(.+)$",
    re.DOTALL,
)
_RE_ANSWER_KEY_HDR = re.compile(
    r"^\s*(ĐÁP\s*ÁN|HƯỚNG\s*DẪN\s*CHẤM|BIỂU\s*ĐIỂM|ĐÁP\s*ÁN\s*VÀ\s*THANG\s*ĐIỂM)\b",
    re.IGNORECASE,
)
_RE_OPTION_LINE = re.compile(
    r"^\s*([A-D])\s*([\.\)])\s*(.*)$",
    re.DOTALL,
)
_RE_INLINE_OPT_SPLIT = re.compile(
    r"(?:^|\t|\s{2,})([A-D])\s*([\.\)])\s*"
)
_RE_EXAM_CODE = re.compile(
    r"(Mã\s*đề(?:\s*số)?\s*[:\.]?\s*)([A-Za-z0-9_\-]+|\.{2,})",
    re.IGNORECASE,
)
_RE_EXAM_NUM = re.compile(
    r"(Đề\s*số\s*[:\.]?\s*)([A-Za-z0-9_\-]+|\.{2,})",
    re.IGNORECASE,
)


@dataclass
class QuestionBlock:
    """A single question spanning one or more top-level body XML elements."""

    section_title: str
    keyword: str  # e.g. "Câu", "Bài", or ""
    original_num: str
    sep: str
    elements: List = field(default_factory=list)
    option_kind: str = "none"  # "none" | "paragraphs" | "inline" | "table"
    option_count: int = 0
    snippet: str = ""
    source_doc: Optional[object] = None


@dataclass
class SectionChunk:
    """A section containing header elements and its list of QuestionBlock items."""

    title: str
    header_elements: List = field(default_factory=list)
    questions: List[QuestionBlock] = field(default_factory=list)
    source_doc: Optional[object] = None


def _el_tag(el) -> str:
    tag = el.tag
    return tag.split("}")[-1] if "}" in tag else tag


def _p_text(p_el) -> str:
    """Extract plain text from a <w:p> element, preserving tabs."""
    parts: List[str] = []
    for node in p_el.iter():
        t = _el_tag(node)
        if t == "t" and node.text:
            parts.append(node.text)
        elif t == "tab":
            parts.append("\t")
    return "".join(parts)


def _clean_snippet(text: str, max_len: int = 90) -> str:
    s = re.sub(r"\s+", " ", text).strip()
    if len(s) > max_len:
        return s[: max_len - 1].rstrip() + "…"
    return s


def _is_answer_key_header(text: str) -> bool:
    return bool(_RE_ANSWER_KEY_HDR.match(text.strip()))


def _is_section_header(text: str) -> bool:
    s = text.strip()
    if not s:
        return False
    if _RE_QUESTION_PRIMARY.match(s):
        return False
    return bool(_RE_SECTION_PHAN.match(s) or _RE_SECTION_ROMAN.match(s))


def _match_question_start(text: str, allow_fallback: bool = False) -> Optional[Tuple[str, str, str, str]]:
    """Return (keyword, num_str, sep, rest_text) if paragraph starts a question."""
    m = _RE_QUESTION_PRIMARY.match(text)
    if m:
        return m.group(1), m.group(2), m.group(3), m.group(4)
    if allow_fallback:
        m2 = _RE_QUESTION_FALLBACK.match(text)
        if m2:
            return "", m2.group(1), m2.group(2), m2.group(3)
    return None


def _detect_options_in_block(elements: List) -> Tuple[str, int, List]:
    """Detect multiple-choice options inside a QuestionBlock's elements.

    Returns (option_kind, option_count, option_refs).
    """
    # 1. Check separate paragraphs starting with A./B./C./D.
    opt_paras: List[Tuple[int, str, str]] = []
    for idx, el in enumerate(elements):
        if _el_tag(el) != "p":
            continue
        txt = _p_text(el)
        m = _RE_OPTION_LINE.match(txt)
        if m:
            opt_paras.append((idx, m.group(1), m.group(2)))

    if len(opt_paras) >= 2:
        letters = [item[1] for item in opt_paras]
        expected = [chr(ord("A") + i) for i in range(len(letters))]
        if letters == expected:
            return "paragraphs", len(opt_paras), [item[0] for item in opt_paras]

    # 2. Check table inside the question block with A./B./C./D. cells
    for idx, el in enumerate(elements):
        if _el_tag(el) != "tbl":
            continue
        cell_opts: List[Tuple[object, str, str]] = []
        for tc in el.findall(".//" + qn("w:tc")):
            paras = tc.findall(qn("w:p"))
            if not paras:
                continue
            first_txt = _p_text(paras[0]).strip()
            m = _RE_OPTION_LINE.match(first_txt)
            if m:
                cell_opts.append((tc, m.group(1), m.group(2)))
        if len(cell_opts) >= 2:
            letters = [c[1] for c in cell_opts]
            expected = [chr(ord("A") + i) for i in range(len(letters))]
            if letters == expected:
                return "table", len(cell_opts), [(idx, cell_opts)]

    # 3. Check inline options in a single paragraph (e.g. "A. 10   B. 20   C. 30   D. 40")
    for idx, el in enumerate(elements):
        if _el_tag(el) != "p":
            continue
        txt = _p_text(el)
        matches = list(_RE_INLINE_OPT_SPLIT.finditer(txt))
        if len(matches) >= 2:
            letters = [m.group(1) for m in matches]
            expected = [chr(ord("A") + i) for i in range(len(letters))]
            if letters == expected:
                return "inline", len(matches), [idx]

    return "none", 0, []


def _parse_body_structure(doc: Document):
    """Parse doc body into (preamble, sections, epilogue, sect_pr)."""
    body = doc._body._body
    children = list(body)
    sect_pr = None
    if children and _el_tag(children[-1]) == "sectPr":
        sect_pr = children[-1]
        children = children[:-1]

    # Determine whether primary Câu/Bài markers exist
    has_primary = any(
        _el_tag(el) == "p" and _RE_QUESTION_PRIMARY.match(_p_text(el))
        for el in children
    )
    allow_fallback = not has_primary

    preamble: List = []
    sections: List[SectionChunk] = []
    epilogue: List = []

    current_section: Optional[SectionChunk] = None
    current_q: Optional[QuestionBlock] = None
    in_epilogue = False

    for el in children:
        if in_epilogue:
            epilogue.append(el)
            continue

        tag = _el_tag(el)
        if tag == "p":
            txt = _p_text(el)
            if _is_answer_key_header(txt):
                in_epilogue = True
                current_q = None
                epilogue.append(el)
                continue

            q_match = _match_question_start(txt, allow_fallback=allow_fallback)
            if q_match is not None:
                kw, num_str, sep, rest = q_match
                if current_section is None:
                    current_section = SectionChunk(title="Đề thi")
                    sections.append(current_section)
                current_q = QuestionBlock(
                    section_title=current_section.title,
                    keyword=kw,
                    original_num=num_str,
                    sep=sep,
                    elements=[el],
                    snippet=_clean_snippet(rest or txt),
                )
                current_section.questions.append(current_q)
                continue

            if _is_section_header(txt):
                current_q = None
                current_section = SectionChunk(title=_clean_snippet(txt, 60), header_elements=[el])
                sections.append(current_section)
                continue

        # Attach non-header, non-question-start elements
        if current_q is not None:
            current_q.elements.append(el)
        elif current_section is not None:
            current_section.header_elements.append(el)
        else:
            preamble.append(el)

    # Detect options for each QuestionBlock
    for sec in sections:
        for q in sec.questions:
            kind, count, _refs = _detect_options_in_block(q.elements)
            q.option_kind = kind
            q.option_count = count

    return preamble, sections, epilogue, sect_pr


def _clone_elements_with_media(elements: List, src_doc: Document, dst_doc: Document, rid_cache: Dict[str, str]) -> List:
    """Deep-copy XML elements from src_doc to dst_doc, remapping relationships and stripping unsafe mid-doc sectPr."""
    r_embed_attr = qn("r:embed")
    r_id_attr = qn("r:id")
    r_link_attr = qn("r:link")
    ppr_tag = qn("w:pPr")
    sectpr_tag = qn("w:sectPr")
    cloned = []
    for el in elements:
        el_copy = deepcopy(el)
        # Strip mid-paragraph sectPr (may carry headerReference/footerReference rIds)
        if _el_tag(el_copy) == "p":
            ppr = el_copy.find(ppr_tag)
            if ppr is not None:
                for sp in ppr.findall(sectpr_tag):
                    ppr.remove(sp)

        for node in el_copy.iter():
            for attr in (r_embed_attr, r_id_attr, r_link_attr):
                old_rid = node.get(attr)
                if not old_rid:
                    continue
                if old_rid in rid_cache:
                    node.set(attr, rid_cache[old_rid])
                    continue
                rel = src_doc.part.rels.get(old_rid)
                if rel is None:
                    continue
                if rel.is_external:
                    new_rid = dst_doc.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                else:
                    new_rid = dst_doc.part.relate_to(rel.target_part, rel.reltype)
                rid_cache[old_rid] = new_rid
                node.set(attr, new_rid)
        cloned.append(el_copy)
    return cloned


def _sanitize_doc_ooxml(doc: Document):
    """Ensure unique drawing/bookmark IDs and remove _GoBack bookmarks so Word opens cleanly."""
    body = doc._body._body
    docpr_tag = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"
    cnvpr_tag = "{http://schemas.openxmlformats.org/drawingml/2006/picture}cNvPr"
    bm_start_tag = qn("w:bookmarkStart")
    bm_end_tag = qn("w:bookmarkEnd")
    w_id_attr = qn("w:id")
    w_name_attr = qn("w:name")

    # 1. Re-assign unique sequential IDs to all wp:docPr and pic:cNvPr
    next_draw_id = 1
    for node in body.iter(docpr_tag):
        node.set("id", str(next_draw_id))
        next_draw_id += 1
    for node in body.iter(cnvpr_tag):
        node.set("id", str(next_draw_id))
        next_draw_id += 1

    # 2. Remove _GoBack bookmarks and ensure unique bookmark IDs/names
    goback_ids = set()
    for bs in list(body.iter(bm_start_tag)):
        if bs.get(w_name_attr) == "_GoBack":
            bid = bs.get(w_id_attr)
            if bid is not None:
                goback_ids.add(bid)
            parent = bs.getparent()
            if parent is not None:
                parent.remove(bs)
    if goback_ids:
        for be in list(body.iter(bm_end_tag)):
            if be.get(w_id_attr) in goback_ids:
                parent = be.getparent()
                if parent is not None:
                    parent.remove(be)

    # Re-index remaining bookmarks sequentially in document order
    bm_id_map: Dict[str, List[str]] = {}
    seen_names: Dict[str, int] = {}
    next_bm_id = 1
    for node in body.iter():
        if node.tag == bm_start_tag:
            old_id = node.get(w_id_attr) or ""
            new_id = str(next_bm_id)
            next_bm_id += 1
            bm_id_map.setdefault(old_id, []).append(new_id)
            node.set(w_id_attr, new_id)

            bname = node.get(w_name_attr)
            if bname:
                cnt = seen_names.get(bname, 0)
                seen_names[bname] = cnt + 1
                if cnt > 0:
                    node.set(w_name_attr, f"{bname}_{cnt}")
        elif node.tag == bm_end_tag:
            old_id = node.get(w_id_attr) or ""
            queue = bm_id_map.get(old_id)
            if queue:
                node.set(w_id_attr, queue.pop(0))
            else:
                # Orphan bookmarkEnd — remove to prevent Word repair warning
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)


def _normalize_bank_paths(
    question_bank_path: Optional[str] = None,
    question_bank_paths: Optional[Sequence[str]] = None,
) -> List[str]:
    """Normalize single or multiple question bank paths into a deduplicated list."""
    paths: List[str] = []
    seen = set()
    candidates: List[str] = []
    if question_bank_paths:
        candidates.extend(question_bank_paths)
    if question_bank_path and question_bank_path.strip():
        candidates.append(question_bank_path)
    for p in candidates:
        p_clean = (p or "").strip()
        if not p_clean:
            continue
        norm = os.path.normcase(os.path.abspath(p_clean))
        if norm not in seen:
            seen.add(norm)
            paths.append(p_clean)
    return paths


def _load_merged_bank_sections(bank_paths: List[str]) -> Tuple[List[SectionChunk], List]:
    """Load and merge sections from one or more question bank .docx files."""
    merged: List[SectionChunk] = []
    by_key: Dict[str, SectionChunk] = {}
    last_epilogue: List = []

    for p in bank_paths:
        if not os.path.exists(p):
            raise FileNotFoundError(f"Không tìm thấy file thư viện câu hỏi: {p}")
        src_doc = Document(p)
        _bp, secs, epilogue, _sp = _parse_body_structure(src_doc)
        if epilogue and not last_epilogue:
            last_epilogue = epilogue
        for sec in secs:
            for q in sec.questions:
                q.source_doc = src_doc
            key = re.sub(r"\s+", " ", sec.title).strip().lower()
            if key in by_key:
                by_key[key].questions.extend(sec.questions)
            else:
                sec_copy = SectionChunk(
                    title=sec.title,
                    header_elements=list(sec.header_elements),
                    questions=list(sec.questions),
                    source_doc=src_doc,
                )
                by_key[key] = sec_copy
                merged.append(sec_copy)

    return merged, last_epilogue


def _make_section_header_p(title_text: str):
    """Create a bold <w:p> section header element."""
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rPr.append(OxmlElement("w:b"))
    r.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = title_text
    r.append(t)
    p.append(r)
    return p


def _question_fingerprint(q: QuestionBlock) -> str:
    """Normalized text fingerprint of a question (excluding leading 'Câu X.') for deduplication."""
    parts = [_p_text(el) for el in q.elements if _el_tag(el) == "p"]
    joined = " ".join(parts)
    m = _RE_QUESTION_PRIMARY.match(joined)
    if m:
        joined = m.group(4)
    else:
        m2 = _RE_QUESTION_FALLBACK.match(joined)
        if m2:
            joined = m2.group(3)
    return re.sub(r"\s+", " ", joined).strip().lower()


def _deduplicate_questions(questions: List[QuestionBlock], seen: set) -> List[QuestionBlock]:
    """Filter out duplicate questions using `seen` fingerprint set."""
    unique: List[QuestionBlock] = []
    for q in questions:
        fp = _question_fingerprint(q)
        if fp and fp in seen:
            continue
        if fp:
            seen.add(fp)
        unique.append(q)
    return unique


def _enforce_two_parts(
    sections: List[SectionChunk],
    seen: Optional[set] = None,
) -> List[SectionChunk]:
    """Normalize arbitrary sections into at most 2 non-overlapping parts:
    Part 1: Trắc nghiệm, Part 2: Tự luận (no duplicates within or between parts).
    """
    if seen is None:
        seen = set()

    mc_qs: List[QuestionBlock] = []
    essay_qs: List[QuestionBlock] = []
    mc_hdr_els: List = []
    mc_hdr_doc = None
    essay_hdr_els: List = []
    essay_hdr_doc = None

    for sec in sections:
        t_low = sec.title.lower()
        is_mc_sec = "trắc nghiệm" in t_low
        is_es_sec = "tự luận" in t_low

        if is_mc_sec and not mc_hdr_els and sec.header_elements:
            mc_hdr_els = list(sec.header_elements)
            mc_hdr_doc = sec.source_doc
        if is_es_sec and not essay_hdr_els and sec.header_elements:
            essay_hdr_els = list(sec.header_elements)
            essay_hdr_doc = sec.source_doc

        for q in sec.questions:
            if q.option_kind != "none":
                mc_qs.append(q)
            elif is_mc_sec and not is_es_sec:
                mc_qs.append(q)
            else:
                essay_qs.append(q)

    mc_qs = _deduplicate_questions(mc_qs, seen)
    essay_qs = _deduplicate_questions(essay_qs, seen)

    out: List[SectionChunk] = []
    if mc_qs:
        for q in mc_qs:
            q.section_title = "I. TRẮC NGHIỆM"
        if not mc_hdr_els:
            mc_hdr_els = [_make_section_header_p("I. TRẮC NGHIỆM")]
            mc_hdr_doc = None
        out.append(
            SectionChunk(
                title="I. TRẮC NGHIỆM",
                header_elements=mc_hdr_els,
                questions=mc_qs,
                source_doc=mc_hdr_doc,
            )
        )
    if essay_qs:
        es_title = "II. TỰ LUẬN" if mc_qs else "I. TỰ LUẬN"
        for q in essay_qs:
            q.section_title = es_title
        if not essay_hdr_els:
            essay_hdr_els = [_make_section_header_p(es_title)]
            essay_hdr_doc = None
        out.append(
            SectionChunk(
                title=es_title,
                header_elements=essay_hdr_els,
                questions=essay_qs,
                source_doc=essay_hdr_doc,
            )
        )
    return out


def _load_split_bank_sections(
    mc_paths: List[str],
    essay_paths: List[str],
) -> Tuple[List[SectionChunk], List[SectionChunk], List]:
    """Load MC and Essay bank files into strictly 2 non-overlapping parts without duplicates."""
    seen: set = set()
    mc_secs: List[SectionChunk] = []
    essay_secs: List[SectionChunk] = []
    epilogue: List = []

    if mc_paths:
        raw_mc, ep1 = _load_merged_bank_sections(mc_paths)
        if ep1:
            epilogue = ep1
        mc_qs: List[QuestionBlock] = []
        hdr_els: List = []
        hdr_doc = None
        for sec in raw_mc:
            if not hdr_els and sec.header_elements and "trắc nghiệm" in sec.title.lower():
                hdr_els = list(sec.header_elements)
                hdr_doc = sec.source_doc
            for q in sec.questions:
                if q.option_kind != "none" or "trắc nghiệm" in sec.title.lower():
                    mc_qs.append(q)
        mc_qs = _deduplicate_questions(mc_qs, seen)
        if mc_qs:
            for q in mc_qs:
                q.section_title = "I. TRẮC NGHIỆM"
            if not hdr_els and essay_paths:
                hdr_els = [_make_section_header_p("I. TRẮC NGHIỆM")]
                hdr_doc = None
            mc_secs.append(
                SectionChunk(
                    title="I. TRẮC NGHIỆM",
                    header_elements=hdr_els,
                    questions=mc_qs,
                    source_doc=hdr_doc,
                )
            )

    if essay_paths:
        raw_es, ep2 = _load_merged_bank_sections(essay_paths)
        if ep2 and not epilogue:
            epilogue = ep2
        es_qs: List[QuestionBlock] = []
        hdr_els = []
        hdr_doc = None
        default_title = "II. TỰ LUẬN" if mc_secs else "I. TỰ LUẬN"
        for sec in raw_es:
            if not hdr_els and sec.header_elements and "tự luận" in sec.title.lower():
                hdr_els = list(sec.header_elements)
                hdr_doc = sec.source_doc
            for q in sec.questions:
                if q.option_kind == "none" or "tự luận" in sec.title.lower():
                    es_qs.append(q)
        es_qs = _deduplicate_questions(es_qs, seen)
        if es_qs:
            for q in es_qs:
                q.section_title = default_title
            if not hdr_els and mc_secs:
                hdr_els = [_make_section_header_p(default_title)]
                hdr_doc = None
            essay_secs.append(
                SectionChunk(
                    title=default_title,
                    header_elements=hdr_els,
                    questions=es_qs,
                    source_doc=hdr_doc,
                )
            )

    return mc_secs, essay_secs, epilogue


def inspect_exam_template(
    template_path: str,
    question_bank_path: Optional[str] = None,
    question_bank_paths: Optional[Sequence[str]] = None,
    mc_bank_paths: Optional[Sequence[str]] = None,
    essay_bank_paths: Optional[Sequence[str]] = None,
) -> Dict:
    """Inspect a .docx exam template (and optional question bank .docx files) and return parsed summary."""
    if not template_path or not os.path.exists(template_path):
        raise FileNotFoundError(f"Không tìm thấy file mẫu đề thi: {template_path}")

    tpl_doc = Document(template_path)
    preamble, tpl_sections, tpl_epilogue, _sect_pr = _parse_body_structure(tpl_doc)
    tpl_q_count = sum(len(s.questions) for s in tpl_sections)
    tpl_mc_count = sum(1 for s in tpl_sections for q in s.questions if q.option_kind != "none")
    tpl_essay_count = tpl_q_count - tpl_mc_count

    mc_paths = _normalize_bank_paths(question_bank_paths=mc_bank_paths)
    essay_paths = _normalize_bank_paths(question_bank_paths=essay_bank_paths)
    bank_paths = _normalize_bank_paths(question_bank_path, question_bank_paths)

    using_split = len(mc_paths) > 0 or len(essay_paths) > 0
    using_bank = using_split or len(bank_paths) > 0

    if using_split:
        mc_secs, essay_secs, epilogue = _load_split_bank_sections(mc_paths, essay_paths)
        sections = mc_secs + essay_secs
        total_bank_files = len(mc_paths) + len(essay_paths)
    elif len(bank_paths) > 0:
        raw_sections, epilogue = _load_merged_bank_sections(bank_paths)
        sections = _enforce_two_parts(raw_sections)
        total_bank_files = len(bank_paths)
    else:
        sections = _enforce_two_parts(tpl_sections)
        epilogue = tpl_epilogue
        total_bank_files = 0

    questions_preview: List[Dict] = []
    sec_summary: List[Tuple[str, int]] = []
    mc_count = 0
    essay_count = 0
    q_idx = 0

    for sec in sections:
        if sec.questions:
            sec_summary.append((sec.title, len(sec.questions)))
        for q in sec.questions:
            q_idx += 1
            if q.option_kind != "none":
                mc_count += 1
                q_type = f"Trắc nghiệm ({q.option_count} đáp án)"
            else:
                essay_count += 1
                q_type = "Tự luận"

            label = f"{q.keyword} {q.original_num}{q.sep}".strip() if q.keyword else f"{q.original_num}{q.sep}".strip()
            questions_preview.append(
                {
                    "index": q_idx,
                    "section": sec.title,
                    "label": label,
                    "type": q_type,
                    "option_count": q.option_count,
                    "snippet": q.snippet,
                }
            )

    # Check if Mã đề / Đề số placeholder exists in template
    has_code = False
    for el in preamble + [p._element for s in tpl_doc.sections for p in (s.header.paragraphs + s.footer.paragraphs)]:
        txt = _p_text(el) if _el_tag(el) == "p" else ""
        if _RE_EXAM_CODE.search(txt) or _RE_EXAM_NUM.search(txt):
            has_code = True
            break
    if not has_code:
        for el in preamble:
            if _el_tag(el) == "tbl":
                for p in el.findall(".//" + qn("w:p")):
                    t = _p_text(p)
                    if _RE_EXAM_CODE.search(t) or _RE_EXAM_NUM.search(t):
                        has_code = True
                        break

    return {
        "total_questions": q_idx,
        "template_question_count": tpl_q_count,
        "template_mc_count": tpl_mc_count,
        "template_essay_count": tpl_essay_count,
        "source_type": "bank" if using_bank else "template",
        "bank_file_count": total_bank_files,
        "mc_questions": mc_count,
        "essay_questions": essay_count,
        "sections": sec_summary,
        "has_exam_code_placeholder": has_code,
        "has_answer_section": len(epilogue) > 0,
        "questions_preview": questions_preview,
    }


def _replace_prefix_number_in_paragraph(p_el, new_num: int, keyword: str, sep: str):
    """Replace the question number in the leading runs of a paragraph, preserving formatting."""
    runs = p_el.findall(qn("w:r"))
    if not runs:
        return

    # Build cumulative text across runs to locate the digits of the question number
    full = []
    spans = []  # (run_el, t_el, start, end)
    pos = 0
    for r in runs:
        for t in r.findall(qn("w:t")):
            txt = t.text or ""
            spans.append((r, t, pos, pos + len(txt)))
            full.append(txt)
            pos += len(txt)
    joined = "".join(full)

    m = _RE_QUESTION_PRIMARY.match(joined)
    if m:
        num_start, num_end = m.span(2)
    else:
        m2 = _RE_QUESTION_FALLBACK.match(joined)
        if not m2:
            return
        num_start, num_end = m2.span(1)

    new_str = str(new_num)
    replaced = False
    for _r, t, s, e in spans:
        if e <= num_start or s >= num_end:
            continue
        local_start = max(0, num_start - s)
        local_end = min(len(t.text or ""), num_end - s)
        orig = t.text or ""
        if not replaced:
            t.text = orig[:local_start] + new_str + orig[local_end:]
            replaced = True
        else:
            t.text = orig[:local_start] + orig[local_end:]


def _replace_leading_option_letter(p_el, new_letter: str):
    """Replace leading option letter (A/B/C/D) in a paragraph while preserving formatting."""
    runs = p_el.findall(qn("w:r"))
    if not runs:
        return
    full = []
    spans = []
    pos = 0
    for r in runs:
        for t in r.findall(qn("w:t")):
            txt = t.text or ""
            spans.append((t, pos, pos + len(txt)))
            full.append(txt)
            pos += len(txt)
    joined = "".join(full)
    m = _RE_OPTION_LINE.match(joined)
    if not m:
        return
    l_start, l_end = m.span(1)
    for t, s, e in spans:
        if s <= l_start < e:
            local = l_start - s
            orig = t.text or ""
            t.text = orig[:local] + new_letter + orig[local + (l_end - l_start) :]
            break


def _shuffle_question_options(q: QuestionBlock, rng: random.Random):
    """Shuffle multiple-choice options inside a QuestionBlock in place."""
    kind, count, refs = _detect_options_in_block(q.elements)
    if kind == "none" or count < 2:
        return

    if kind == "paragraphs":
        opt_indices: List[int] = refs
        opt_els = [q.elements[i] for i in opt_indices]
        perm = list(range(len(opt_els)))
        rng.shuffle(perm)
        shuffled_els = [opt_els[idx] for idx in perm]
        for slot_i, body_idx in enumerate(opt_indices):
            el = shuffled_els[slot_i]
            _replace_leading_option_letter(el, chr(ord("A") + slot_i))
            q.elements[body_idx] = el

    elif kind == "table":
        _tbl_idx, cell_opts = refs[0]
        # Extract non-prefix content per cell, shuffle, and re-attach to A, B, C, D cells
        # Simplest safe approach that preserves all formatting & math/images:
        # Clone paragraphs of each cell, swap the cell's paragraphs, then relabel leading letter!
        orig_paras_per_cell = [[deepcopy(p) for p in tc.findall(qn("w:p"))] for tc, _l, _s in cell_opts]
        perm = list(range(len(cell_opts)))
        rng.shuffle(perm)
        for slot_i, (tc, _l, _s) in enumerate(cell_opts):
            for old_p in tc.findall(qn("w:p")):
                tc.remove(old_p)
            new_paras = orig_paras_per_cell[perm[slot_i]]
            if new_paras:
                _replace_leading_option_letter(new_paras[0], chr(ord("A") + slot_i))
            for np_el in new_paras:
                tc.append(np_el)

    elif kind == "inline":
        p_el = q.elements[refs[0]]
        txt = _p_text(p_el)
        matches = list(_RE_INLINE_OPT_SPLIT.finditer(txt))
        if len(matches) < 2:
            return
        # Extract each option's body text (between marker end and next marker start)
        bodies: List[str] = []
        seps: List[str] = []
        for idx, m in enumerate(matches):
            seps.append(m.group(2))
            b_start = m.end()
            b_end = matches[idx + 1].start() if idx + 1 < len(matches) else len(txt)
            bodies.append(txt[b_start:b_end].strip())

        perm = list(range(len(bodies)))
        rng.shuffle(perm)
        prefix = txt[: matches[0].start()]
        rebuilt_parts = []
        for slot_i in range(len(bodies)):
            letter = chr(ord("A") + slot_i)
            rebuilt_parts.append(f"{letter}{seps[slot_i]} {bodies[perm[slot_i]]}")
        new_txt = (prefix + "\t".join(rebuilt_parts)).strip()

        # Preserve first run's rPr when updating inline paragraph text
        runs = p_el.findall(qn("w:r"))
        if runs:
            first_r = runs[0]
            for r in runs[1:]:
                p_el.remove(r)
            for child in list(first_r):
                if _el_tag(child) != "rPr":
                    first_r.remove(child)
            t_el = OxmlElement("w:t")
            t_el.set(qn("xml:space"), "preserve")
            t_el.text = new_txt
            first_r.append(t_el)


def _update_exam_code_in_paragraph(p_el, code_str: str) -> bool:
    """Update 'Mã đề: ...' or 'Đề số: ...' in a paragraph while preserving formatting."""
    txt = _p_text(p_el)
    m = _RE_EXAM_CODE.search(txt) or _RE_EXAM_NUM.search(txt)
    if not m:
        return False

    c_start, c_end = m.span(2)
    runs = p_el.findall(qn("w:r"))
    pos = 0
    replaced = False
    for r in runs:
        for t in r.findall(qn("w:t")):
            orig = t.text or ""
            s, e = pos, pos + len(orig)
            pos = e
            if e <= c_start or s >= c_end:
                continue
            ls = max(0, c_start - s)
            le = min(len(orig), c_end - s)
            if not replaced:
                t.text = orig[:ls] + code_str + orig[le:]
                replaced = True
            else:
                t.text = orig[:ls] + orig[le:]
    return replaced


def _update_exam_code_in_doc(doc: Document, code_str: str) -> bool:
    """Update exam code across body paragraphs, tables, and headers/footers."""
    updated = False
    for p in doc.paragraphs:
        if _update_exam_code_in_paragraph(p._element, code_str):
            updated = True
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if _update_exam_code_in_paragraph(p._element, code_str):
                        updated = True
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer):
            if hf is None:
                continue
            for p in hf.paragraphs:
                if _update_exam_code_in_paragraph(p._element, code_str):
                    updated = True
            for tbl in hf.tables:
                for row in tbl.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            if _update_exam_code_in_paragraph(p._element, code_str):
                                updated = True
    return updated


def _apply_font_to_doc(doc: Document, font_name: str):
    """Apply uniform font family to all runs in the document if requested."""
    if not font_name or font_name == FONT_KEEP_TEMPLATE:
        return

    def _set_p_font(p_el):
        for r in p_el.findall(".//" + qn("w:r")):
            rPr = r.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r.insert(0, rPr)
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                r_style = rPr.find(qn("w:rStyle"))
                if r_style is not None:
                    r_style.addnext(rFonts)
                else:
                    rPr.insert(0, rFonts)
            rFonts.set(qn("w:ascii"), font_name)
            rFonts.set(qn("w:hAnsi"), font_name)
            rFonts.set(qn("w:cs"), font_name)

    for p in doc.paragraphs:
        _set_p_font(p._element)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _set_p_font(p._element)


def _select_bank_questions(sections: List[SectionChunk], target_count: int, mode: str, rng: random.Random) -> List[SectionChunk]:
    """Select up to `target_count` questions from bank sections, preserving section grouping."""
    total_avail = sum(len(s.questions) for s in sections)
    if target_count <= 0 or target_count >= total_avail:
        out = []
        for s in sections:
            qs = list(s.questions)
            if mode == "shuffle" and len(qs) > 1:
                rng.shuffle(qs)
            out.append(
                SectionChunk(
                    title=s.title,
                    header_elements=list(s.header_elements),
                    questions=qs,
                    source_doc=s.source_doc,
                )
            )
        return out

    # Allocate quota proportionally per section (at least 1 if possible)
    quotas: List[int] = []
    remaining = target_count
    for idx, s in enumerate(sections):
        if idx == len(sections) - 1:
            q_take = min(len(s.questions), remaining)
        else:
            q_take = min(len(s.questions), max(1 if s.questions else 0, round(target_count * len(s.questions) / total_avail)))
            q_take = min(q_take, remaining)
        quotas.append(q_take)
        remaining -= q_take

    # Distribute any leftover quota
    if remaining > 0:
        for idx, s in enumerate(sections):
            room = len(s.questions) - quotas[idx]
            add = min(room, remaining)
            quotas[idx] += add
            remaining -= add

    out: List[SectionChunk] = []
    for s, q_take in zip(sections, quotas):
        if q_take <= 0 and not s.header_elements:
            continue
        qs = list(s.questions)
        if mode == "shuffle":
            rng.shuffle(qs)
        qs = qs[:q_take]
        out.append(
            SectionChunk(
                title=s.title,
                header_elements=list(s.header_elements),
                questions=qs,
                source_doc=s.source_doc,
            )
        )
    return out


def _make_page_break_p():
    """Create a <w:p> containing a page break."""
    p = OxmlElement("w:p")
    r = OxmlElement("w:r")
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    r.append(br)
    p.append(r)
    return p


def _insert_exam_code_banner(doc: Document, code_str: str):
    """Insert a right-aligned bold 'Mã đề: XXX' paragraph at the top of the document body."""
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "right")
    pPr.append(jc)
    p.append(pPr)

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rPr.append(OxmlElement("w:b"))
    r.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = f"Mã đề: {code_str}"
    r.append(t)
    p.append(r)

    body = doc._body._body
    body.insert(0, p)


def generate_exams(
    template_path: str,
    output_dir: str = "",
    num_sets: int = 4,
    mode: str = "shuffle",
    shuffle_questions: bool = True,
    shuffle_options: bool = True,
    update_exam_code: bool = True,
    start_code: int = 101,
    file_prefix: str = "De_Thi",
    font_name: str = FONT_KEEP_TEMPLATE,
    seed: Optional[int] = None,
    question_bank_path: Optional[str] = None,
    question_bank_paths: Optional[Sequence[str]] = None,
    questions_per_exam: int = 0,
    mc_bank_paths: Optional[Sequence[str]] = None,
    essay_bank_paths: Optional[Sequence[str]] = None,
    mc_count: int = 0,
    essay_count: int = 0,
    output_path: Optional[str] = None,
) -> Dict:
    """Generate `num_sets` exam sets either into 1 combined .docx (`output_path`) or separate files (`output_dir`).

    mode:
      - "shuffle": Shuffles questions (within sections) and/or A/B/C/D options.
      - "keep": Keeps the original template order & layout intact across N sets.
    """
    if not template_path or not os.path.exists(template_path):
        raise FileNotFoundError(f"Không tìm thấy file mẫu đề thi: {template_path}")
    mc_paths = _normalize_bank_paths(question_bank_paths=mc_bank_paths)
    essay_paths = _normalize_bank_paths(question_bank_paths=essay_bank_paths)
    bank_paths = _normalize_bank_paths(question_bank_path, question_bank_paths)
    using_split = len(mc_paths) > 0 or len(essay_paths) > 0
    using_bank = using_split or len(bank_paths) > 0

    for bp in mc_paths + essay_paths + bank_paths:
        if not os.path.exists(bp):
            raise FileNotFoundError(f"Không tìm thấy file thư viện câu hỏi: {bp}")
    if num_sets < 1 or num_sets > 100:
        raise ValueError("Số bộ đề cần làm phải từ 1 đến 100.")
    if mode not in ("shuffle", "keep"):
        raise ValueError(f"Chế độ không hợp lệ: {mode}")

    single_file_mode = bool(output_path and output_path.strip())
    if single_file_mode:
        resolved_out_path = os.path.abspath(output_path.strip())
        resolved_out_dir = os.path.dirname(resolved_out_path)
        if resolved_out_dir:
            os.makedirs(resolved_out_dir, exist_ok=True)
    else:
        if not output_dir:
            raise ValueError("Vui lòng chỉ định đường dẫn lưu file hoặc thư mục lưu bộ đề.")
        resolved_out_dir = output_dir
        resolved_out_path = ""
        os.makedirs(resolved_out_dir, exist_ok=True)

    clean_prefix = re.sub(r'[\\/:*?"<>|]+', "_", (file_prefix or "De_Thi").strip()) or "De_Thi"

    info = inspect_exam_template(
        template_path,
        question_bank_paths=bank_paths,
        mc_bank_paths=mc_paths,
        essay_bank_paths=essay_paths,
    )
    base_rng = random.Random(seed)
    generated_files: List[Dict] = []

    target_count = questions_per_exam
    if not using_split and using_bank and target_count <= 0:
        target_count = info["template_question_count"] if info["template_question_count"] > 0 else info["total_questions"]

    eff_mc_count = mc_count if mc_count > 0 else info["template_mc_count"]
    eff_essay_count = essay_count if essay_count > 0 else info["template_essay_count"]

    combined_doc: Optional[Document] = None
    combined_sect_pr = None

    for i in range(num_sets):
        code_val = start_code + i
        code_str = f"{code_val:02d}" if start_code < 100 and num_sets < 100 else str(code_val)
        if single_file_mode:
            filename = os.path.basename(resolved_out_path)
            out_path = resolved_out_path
        else:
            filename = f"{clean_prefix}_Ma_{code_str}.docx" if update_exam_code else f"{clean_prefix}_{i + 1:02d}.docx"
            out_path = os.path.join(resolved_out_dir, filename)

        doc = Document(template_path)
        set_rng = random.Random(base_rng.randint(0, 2**31 - 1))
        set_q_count = info["total_questions"]

        if using_bank:
            preamble, _tpl_sections, epilogue, sect_pr = _parse_body_structure(doc)
            if using_split:
                mc_secs, essay_secs, _bank_ep = _load_split_bank_sections(mc_paths, essay_paths)
                chosen_mc = _select_bank_questions(
                    mc_secs,
                    eff_mc_count,
                    mode if shuffle_questions else "keep",
                    set_rng,
                ) if mc_secs else []
                chosen_essay = _select_bank_questions(
                    essay_secs,
                    eff_essay_count,
                    mode if shuffle_questions else "keep",
                    set_rng,
                ) if essay_secs else []
                chosen_sections = chosen_mc + chosen_essay
            else:
                raw_bank_sections, _bank_epilogue = _load_merged_bank_sections(bank_paths)
                bank_sections = _enforce_two_parts(raw_bank_sections)
                chosen_sections = _select_bank_questions(
                    bank_sections,
                    target_count,
                    mode if shuffle_questions else "keep",
                    set_rng,
                )

            rid_caches: Dict[int, Dict[str, str]] = {}
            running_q_num = 1
            cloned_sections: List[Tuple[List, List[List]]] = []
            for sec in chosen_sections:
                sec_cache = rid_caches.setdefault(id(sec.source_doc), {}) if sec.source_doc is not None else {}
                hdr_els = (
                    _clone_elements_with_media(sec.header_elements, sec.source_doc, doc, sec_cache)
                    if sec.source_doc is not None
                    else [deepcopy(el) for el in sec.header_elements]
                )
                q_el_lists: List[List] = []
                for q in sec.questions:
                    q_cache = rid_caches.setdefault(id(q.source_doc), {}) if q.source_doc is not None else {}
                    q_els = (
                        _clone_elements_with_media(q.elements, q.source_doc, doc, q_cache)
                        if q.source_doc is not None
                        else [deepcopy(el) for el in q.elements]
                    )
                    q_copy = QuestionBlock(
                        section_title=q.section_title,
                        keyword=q.keyword,
                        original_num=q.original_num,
                        sep=q.sep,
                        elements=q_els,
                        option_kind=q.option_kind,
                        option_count=q.option_count,
                        snippet=q.snippet,
                    )
                    _replace_prefix_number_in_paragraph(q_copy.elements[0], running_q_num, q_copy.keyword, q_copy.sep)
                    running_q_num += 1
                    if mode == "shuffle" and shuffle_options and q_copy.option_kind != "none":
                        _shuffle_question_options(q_copy, set_rng)
                    q_el_lists.append(q_copy.elements)
                cloned_sections.append((hdr_els, q_el_lists))

            set_q_count = running_q_num - 1

            body = doc._body._body
            for child in list(body):
                if child is not sect_pr:
                    body.remove(child)

            new_order: List = []
            new_order.extend(preamble)
            for hdr_els, q_el_lists in cloned_sections:
                new_order.extend(hdr_els)
                for q_els in q_el_lists:
                    new_order.extend(q_els)
            new_order.extend(epilogue)

            for el in new_order:
                if sect_pr is not None:
                    sect_pr.addprevious(el)
                else:
                    body.append(el)

        elif mode == "shuffle":
            preamble, raw_sections, epilogue, sect_pr = _parse_body_structure(doc)
            sections = _enforce_two_parts(raw_sections)

            running_q_num = 1
            for sec in sections:
                if shuffle_questions and len(sec.questions) > 1:
                    set_rng.shuffle(sec.questions)

                for q in sec.questions:
                    if shuffle_questions:
                        _replace_prefix_number_in_paragraph(q.elements[0], running_q_num, q.keyword, q.sep)
                    running_q_num += 1
                    if shuffle_options and q.option_kind != "none":
                        _shuffle_question_options(q, set_rng)

            # Rebuild body elements in the new order
            body = doc._body._body
            for child in list(body):
                if child is not sect_pr:
                    body.remove(child)

            new_order = []
            new_order.extend(preamble)
            for sec in sections:
                new_order.extend(sec.header_elements)
                for q in sec.questions:
                    new_order.extend(q.elements)
            new_order.extend(epilogue)

            for el in new_order:
                if sect_pr is not None:
                    sect_pr.addprevious(el)
                else:
                    body.append(el)

        if update_exam_code:
            updated_code = _update_exam_code_in_doc(doc, code_str)
            if not updated_code:
                _insert_exam_code_banner(doc, code_str)

        _apply_font_to_doc(doc, font_name)

        if single_file_mode:
            if combined_doc is None:
                combined_doc = doc
                children = list(combined_doc._body._body)
                if children and _el_tag(children[-1]) == "sectPr":
                    combined_sect_pr = children[-1]
            else:
                pb = _make_page_break_p()
                if combined_sect_pr is not None:
                    combined_sect_pr.addprevious(pb)
                else:
                    combined_doc._body._body.append(pb)

                src_children = [el for el in list(doc._body._body) if _el_tag(el) != "sectPr"]
                cloned_els = _clone_elements_with_media(src_children, doc, combined_doc, {})
                for el in cloned_els:
                    if combined_sect_pr is not None:
                        combined_sect_pr.addprevious(el)
                    else:
                        combined_doc._body._body.append(el)
        else:
            _sanitize_doc_ooxml(doc)
            doc.save(out_path)

        generated_files.append(
            {
                "set_index": i + 1,
                "code": code_str,
                "file_path": out_path,
                "filename": filename,
                "question_count": set_q_count,
                "mode_label": "Xáo trộn" if mode == "shuffle" else "Giữ nguyên mẫu",
            }
        )

    if single_file_mode and combined_doc is not None:
        _sanitize_doc_ooxml(combined_doc)
        combined_doc.save(resolved_out_path)

    return {
        "output_path": resolved_out_path if single_file_mode else (generated_files[0]["file_path"] if generated_files else ""),
        "output_dir": resolved_out_dir,
        "single_file": single_file_mode,
        "generated_files": generated_files,
        "mode": mode,
        "num_sets": num_sets,
        "total_questions": generated_files[0]["question_count"] if generated_files else info["total_questions"],
        "mc_questions": info["mc_questions"],
        "essay_questions": info["essay_questions"],
        "source_type": info["source_type"],
    }
