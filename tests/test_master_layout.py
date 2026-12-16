# -*- coding: utf-8 -*-
"""Verify that `1. File Tuần mẫu (.docx)` preserves its full layout & decoration as the master template."""

import os
import sys
import tempfile
import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.docx_merger import build_weekly_docx
from tao_tuan_auto import DEFAULT_SUBJECTS_ROOT, find_subject_files_for_week
from tests.verify_output import verify_docx


def test_master_decoration_preserved():
    tuan1_src = r"C:\Users\kimsh\Documents\TUAN 1 - 2026-2027.docx"
    tuan2_lbg = r"C:\Users\kimsh\Documents\TUAN 2 - 2026-2027.docx"
    subjects = find_subject_files_for_week(DEFAULT_SUBJECTS_ROOT, 2)
    assert len(subjects) >= 5, f"Missing subject files in {DEFAULT_SUBJECTS_ROOT}"

    with tempfile.TemporaryDirectory() as tmp:
        # Build a decorated version of Week 1 as `1. File Tuần mẫu`
        decorated_tpl = os.path.join(tmp, "Mau_Trang_Tri.docx")
        d = docx.Document(tuan1_src)
        sec = d.sections[0]
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False
        sec.header.paragraphs[0].text = "TRƯỜNG TIỂU HỌC MẪU TRANG TRÍ"
        sec.footer.paragraphs[0].text = "Giáo án Tuần mẫu - Nguyễn Thanh"
        # Add page borders
        sec._sectPr.append(
            parse_xml(
                f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
                f'<w:top w:val="single" w:sz="12" w:space="24" w:color="1D4ED8"/>'
                f'<w:bottom w:val="single" w:sz="12" w:space="24" w:color="1D4ED8"/>'
                f'</w:pgBorders>'
            )
        )
        # Shade header row of Table 0 with custom blue D9E8FF
        for cell in d.tables[0].rows[0].cells:
            cell._tc.get_or_add_tcPr().append(
                parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="D9E8FF"/>')
            )
        # Customize separator paragraph (body[66])
        for p in d.paragraphs:
            if p.text.strip().startswith("-----"):
                p.runs[0].text = "══════ ★ ══════"
                break
        d.save(decorated_tpl)

        out_path = os.path.join(tmp, "Tuan2_Theo_Mau_Trang_Tri.docx")
        res = build_weekly_docx(
            template_week1_path=decorated_tpl,
            lbg_week_path=tuan2_lbg,
            subject_files=subjects,
            output_path=out_path,
        )
        assert res["missing"] == 0, res
        verify_docx(out_path)

        out_doc = docx.Document(out_path)
        out_sec = out_doc.sections[0]
        assert out_sec.header.paragraphs[0].text == "TRƯỜNG TIỂU HỌC MẪU TRANG TRÍ"
        assert out_sec.footer.paragraphs[0].text == "Giáo án Tuần mẫu - Nguyễn Thanh"
        assert out_sec._sectPr.find(qn("w:pgBorders")) is not None
        assert "TUẦN 02" in out_doc.paragraphs[0].text
        # Check custom Table 0 blue shading preserved on row 0
        shds = out_doc.tables[0].rows[0].cells[0]._tc.xpath(".//w:shd/@w:fill")
        assert "D9E8FF" in shds, f"Expected D9E8FF shading on Table 0 row 0, got {shds}"
        # Check Week 2 data filled into Table 0
        assert "Anh em sinh đôi" in out_doc.tables[0].rows[2].cells[4].text
        # Check custom separator preserved in body
        assert any("══════ ★ ══════" in p.text for p in out_doc.paragraphs)
        print("[PASS] Master template decoration, headers, footers, borders, Table 0 shading & separators 100% preserved!")


if __name__ == "__main__":
    test_master_decoration_preserved()
