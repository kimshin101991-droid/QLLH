import os
import tempfile
import unittest

from docx import Document

from core.exam_generator import generate_exams, inspect_exam_template


def _build_sample_exam(path: str):
    doc = Document()
    doc.add_paragraph("TRƯỜNG TIỂU HỌC MẪU")
    doc.add_paragraph("ĐỀ KIỂM TRA GIỮA KỲ - Mã đề: 000")

    doc.add_paragraph("I. TRẮC NGHIỆM")

    # Q1: separate paragraph options
    p1 = doc.add_paragraph()
    r1 = p1.add_run("Câu 1.")
    r1.bold = True
    p1.add_run(" Kết quả của phép tính 12 + 8 là bao nhiêu?")
    doc.add_paragraph("A. 18")
    doc.add_paragraph("B. 20")
    doc.add_paragraph("C. 22")
    doc.add_paragraph("D. 24")

    # Q2: inline options
    doc.add_paragraph("Câu 2. Số lớn nhất có hai chữ số là:")
    doc.add_paragraph("A. 90\tB. 98\tC. 99\tD. 10")

    # Q3: 2x2 table options
    doc.add_paragraph("Câu 3. Hình vuông có cạnh 5cm thì chu vi là:")
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "A. 10 cm"
    tbl.cell(0, 1).text = "B. 15 cm"
    tbl.cell(1, 0).text = "C. 20 cm"
    tbl.cell(1, 1).text = "D. 25 cm"

    doc.add_paragraph("II. TỰ LUẬN")
    doc.add_paragraph("Câu 4. Đặt tính rồi tính: 125 + 347.")
    doc.add_paragraph("Bài 5. Giải bài toán có lời văn về chu vi hình chữ nhật.")

    doc.add_paragraph("ĐÁP ÁN")
    doc.add_paragraph("Câu 1: B, Câu 2: C, Câu 3: C")

    doc.save(path)


class TestExamGenerator(unittest.TestCase):
    def test_inspect_and_generate_shuffle_and_keep(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl_path = os.path.join(tmp, "Mau_De.docx")
            _build_sample_exam(tpl_path)

            info = inspect_exam_template(tpl_path)
            self.assertEqual(info["total_questions"], 5)
            self.assertEqual(info["mc_questions"], 3)
            self.assertEqual(info["essay_questions"], 2)
            self.assertTrue(info["has_exam_code_placeholder"])
            self.assertTrue(info["has_answer_section"])

            # Test shuffle mode with 3 sets
            shuffle_dir = os.path.join(tmp, "shuffle_out")
            res_shuf = generate_exams(
                template_path=tpl_path,
                output_dir=shuffle_dir,
                num_sets=3,
                mode="shuffle",
                shuffle_questions=True,
                shuffle_options=True,
                update_exam_code=True,
                start_code=101,
                file_prefix="De_Toan",
                seed=42,
            )
            self.assertEqual(res_shuf["num_sets"], 3)
            self.assertEqual(len(res_shuf["generated_files"]), 3)

            for idx, item in enumerate(res_shuf["generated_files"]):
                self.assertTrue(os.path.exists(item["file_path"]))
                d = Document(item["file_path"])
                texts = [p.text for p in d.paragraphs if p.text.strip()]
                expected_code = str(101 + idx)
                self.assertTrue(any(f"Mã đề: {expected_code}" in t for t in texts))
                # Section order preserved
                i_tn = next(i for i, t in enumerate(texts) if "I. TRẮC NGHIỆM" in t)
                i_tl = next(i for i, t in enumerate(texts) if "II. TỰ LUẬN" in t)
                i_da = next(i for i, t in enumerate(texts) if "ĐÁP ÁN" in t)
                self.assertLess(i_tn, i_tl)
                self.assertLess(i_tl, i_da)
                # Sequential renumbering 1..3 in TN and 4..5 in TL
                tn_qs = [t for t in texts[i_tn:i_tl] if t.startswith("Câu ")]
                self.assertEqual(len(tn_qs), 3)
                self.assertTrue(tn_qs[0].startswith("Câu 1."))
                self.assertTrue(tn_qs[1].startswith("Câu 2."))
                self.assertTrue(tn_qs[2].startswith("Câu 3."))

            # Test keep mode with 2 sets
            keep_dir = os.path.join(tmp, "keep_out")
            res_keep = generate_exams(
                template_path=tpl_path,
                output_dir=keep_dir,
                num_sets=2,
                mode="keep",
                update_exam_code=True,
                start_code=1,
                file_prefix="De_Goc",
            )
            self.assertEqual(len(res_keep["generated_files"]), 2)
            d1 = Document(res_keep["generated_files"][0]["file_path"])
            texts1 = [p.text for p in d1.paragraphs if p.text.strip()]
            self.assertTrue(any("Mã đề: 01" in t for t in texts1))
            self.assertTrue(any("Câu 1. Kết quả của phép tính 12 + 8" in t for t in texts1))

    def test_question_bank_into_template_frame(self):
        with tempfile.TemporaryDirectory() as tmp:
            frame_path = os.path.join(tmp, "Khung_De.docx")
            bank_path = os.path.join(tmp, "Thu_Vien_Cau_Hoi.docx")

            frame_doc = Document()
            frame_doc.add_paragraph("TRƯỜNG TIỂU HỌC A")
            frame_doc.add_paragraph("KIỂM TRA CUỐI KỲ - Mã đề: 000")
            frame_doc.add_paragraph("Họ và tên: ....................................")
            frame_doc.save(frame_path)

            _build_sample_exam(bank_path)

            info = inspect_exam_template(frame_path, question_bank_path=bank_path)
            self.assertEqual(info["source_type"], "bank")
            self.assertEqual(info["total_questions"], 5)

            out_dir = os.path.join(tmp, "bank_out")
            res = generate_exams(
                template_path=frame_path,
                question_bank_path=bank_path,
                questions_per_exam=3,
                output_dir=out_dir,
                num_sets=2,
                mode="shuffle",
                start_code=201,
                file_prefix="De_Tu_Thu_Vien",
                seed=7,
            )
            self.assertEqual(res["source_type"], "bank")
            self.assertEqual(res["total_questions"], 3)
            self.assertEqual(len(res["generated_files"]), 2)

            d_out = Document(res["generated_files"][0]["file_path"])
            texts = [p.text for p in d_out.paragraphs if p.text.strip()]
            self.assertTrue(any("TRƯỜNG TIỂU HỌC A" in t for t in texts))
            self.assertTrue(any("Mã đề: 201" in t for t in texts))
            self.assertTrue(any("Họ và tên:" in t for t in texts))

    def test_multiple_question_bank_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            frame_path = os.path.join(tmp, "Khung_De.docx")
            bank1_path = os.path.join(tmp, "Ngan_Hang_1.docx")
            bank2_path = os.path.join(tmp, "Ngan_Hang_2.docx")

            frame_doc = Document()
            frame_doc.add_paragraph("ĐỀ KIỂM TRA - Mã đề: 000")
            frame_doc.save(frame_path)

            b1 = Document()
            b1.add_paragraph("I. TRẮC NGHIỆM")
            b1.add_paragraph("Câu 1. Thủ đô của Việt Nam là gì?")
            b1.add_paragraph("A. Hà Nội")
            b1.add_paragraph("B. Huế")
            b1.save(bank1_path)

            b2 = Document()
            b2.add_paragraph("I. TRẮC NGHIỆM")
            b2.add_paragraph("Câu 1. 2 + 3 bằng mấy?")
            b2.add_paragraph("A. 4")
            b2.add_paragraph("B. 5")
            b2.add_paragraph("II. TỰ LUẬN")
            b2.add_paragraph("Câu 2. Viết một đoạn văn ngắn.")
            b2.save(bank2_path)

            info = inspect_exam_template(frame_path, question_bank_paths=[bank1_path, bank2_path])
            self.assertEqual(info["source_type"], "bank")
            self.assertEqual(info["bank_file_count"], 2)
            self.assertEqual(info["total_questions"], 3)
            self.assertEqual(info["mc_questions"], 2)
            self.assertEqual(info["essay_questions"], 1)

            out_dir = os.path.join(tmp, "multi_bank_out")
            res = generate_exams(
                template_path=frame_path,
                question_bank_paths=[bank1_path, bank2_path],
                output_dir=out_dir,
                num_sets=2,
                mode="shuffle",
                start_code=301,
                file_prefix="De_Tong_Hop",
                seed=11,
            )
            self.assertEqual(res["total_questions"], 3)
            self.assertEqual(len(res["generated_files"]), 2)
            d_out = Document(res["generated_files"][0]["file_path"])
            texts = [p.text for p in d_out.paragraphs if p.text.strip()]
            self.assertTrue(any("Mã đề: 301" in t for t in texts))
            self.assertEqual(sum(1 for t in texts if "I. TRẮC NGHIỆM" in t), 1)

    def test_separate_mc_and_essay_banks(self):
        with tempfile.TemporaryDirectory() as tmp:
            frame_path = os.path.join(tmp, "Khung_De.docx")
            mc1_path = os.path.join(tmp, "TN_1.docx")
            mc2_path = os.path.join(tmp, "TN_2.docx")
            es_path = os.path.join(tmp, "TL.docx")

            frame_doc = Document()
            frame_doc.add_paragraph("ĐỀ THI HỌC KỲ - Mã đề: 000")
            frame_doc.save(frame_path)

            d_mc1 = Document()
            d_mc1.add_paragraph("Câu 1. 1 + 1 = ?")
            d_mc1.add_paragraph("A. 1")
            d_mc1.add_paragraph("B. 2")
            d_mc1.add_paragraph("Câu 2. 2 + 2 = ?")
            d_mc1.add_paragraph("A. 3")
            d_mc1.add_paragraph("B. 4")
            d_mc1.save(mc1_path)

            d_mc2 = Document()
            d_mc2.add_paragraph("Câu 1. 3 + 3 = ?")
            d_mc2.add_paragraph("A. 5")
            d_mc2.add_paragraph("B. 6")
            d_mc2.save(mc2_path)

            d_es = Document()
            d_es.add_paragraph("Câu 1. Trình bày cách tính chu vi hình vuông.")
            d_es.add_paragraph("Bài 2. Giải bài toán có lời văn.")
            d_es.save(es_path)

            info = inspect_exam_template(
                frame_path,
                mc_bank_paths=[mc1_path, mc2_path],
                essay_bank_paths=[es_path],
            )
            self.assertEqual(info["source_type"], "bank")
            self.assertEqual(info["bank_file_count"], 3)
            self.assertEqual(info["mc_questions"], 3)
            self.assertEqual(info["essay_questions"], 2)

            out_dir = os.path.join(tmp, "split_out")
            res = generate_exams(
                template_path=frame_path,
                output_dir=out_dir,
                num_sets=2,
                mode="shuffle",
                start_code=401,
                file_prefix="De_Tach_Phan",
                mc_bank_paths=[mc1_path, mc2_path],
                essay_bank_paths=[es_path],
                mc_count=2,
                essay_count=1,
                seed=99,
            )
            self.assertEqual(res["total_questions"], 3)
            d_out = Document(res["generated_files"][0]["file_path"])
            texts = [p.text for p in d_out.paragraphs if p.text.strip()]
            self.assertTrue(any("Mã đề: 401" in t for t in texts))
            self.assertTrue(any("I. TRẮC NGHIỆM" in t for t in texts))
            self.assertTrue(any("II. TỰ LUẬN" in t for t in texts))

    def test_preserve_template_question_counts_with_split_banks(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl_path = os.path.join(tmp, "Mau_De_5_Cau.docx")
            mc_bank = os.path.join(tmp, "Ngan_Hang_TN.docx")
            es_bank = os.path.join(tmp, "Ngan_Hang_TL.docx")

            # Template has 3 MC + 2 Essay = 5 questions
            _build_sample_exam(tpl_path)

            # MC bank has 5 questions
            d_mc = Document()
            for idx in range(1, 6):
                d_mc.add_paragraph(f"Câu {idx}. Câu hỏi trắc nghiệm {idx}?")
                d_mc.add_paragraph("A. Đáp án 1")
                d_mc.add_paragraph("B. Đáp án 2")
            d_mc.save(mc_bank)

            # Essay bank has 4 questions
            d_es = Document()
            for idx in range(1, 5):
                d_es.add_paragraph(f"Bài {idx}. Câu hỏi tự luận {idx}.")
            d_es.save(es_bank)

            info = inspect_exam_template(tpl_path, mc_bank_paths=[mc_bank], essay_bank_paths=[es_bank])
            self.assertEqual(info["template_question_count"], 5)
            self.assertEqual(info["template_mc_count"], 3)
            self.assertEqual(info["template_essay_count"], 2)

            out_dir = os.path.join(tmp, "match_tpl_out")
            res = generate_exams(
                template_path=tpl_path,
                output_dir=out_dir,
                num_sets=2,
                mode="shuffle",
                mc_bank_paths=[mc_bank],
                essay_bank_paths=[es_bank],
                mc_count=0,
                essay_count=0,
                seed=5,
            )
            # Output should match the template's 3 MC + 2 Essay = 5 questions
            self.assertEqual(res["total_questions"], 5)
            d_out = Document(res["generated_files"][0]["file_path"])
            out_info = inspect_exam_template(res["generated_files"][0]["file_path"])
            self.assertEqual(out_info["mc_questions"], 3)
            self.assertEqual(out_info["essay_questions"], 2)

    def test_single_combined_docx_with_changing_codes(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl_path = os.path.join(tmp, "Mau_De.docx")
            out_file = os.path.join(tmp, "Bo_De_Gop_Chung.docx")
            _build_sample_exam(tpl_path)

            res = generate_exams(
                template_path=tpl_path,
                output_path=out_file,
                num_sets=3,
                mode="shuffle",
                start_code=101,
                seed=12,
            )
            self.assertTrue(res["single_file"])
            self.assertEqual(res["output_path"], os.path.abspath(out_file))
            self.assertTrue(os.path.exists(out_file))
            self.assertEqual(len(res["generated_files"]), 3)

            combined = Document(out_file)
            texts = [p.text for p in combined.paragraphs if p.text.strip()]
            self.assertTrue(any("Mã đề: 101" in t for t in texts))
            self.assertTrue(any("Mã đề: 102" in t for t in texts))
            self.assertTrue(any("Mã đề: 103" in t for t in texts))
            # 2 page breaks separating 3 sets
            br_count = len(combined._body._body.xpath('.//w:br[@w:type="page"]'))
            self.assertGreaterEqual(br_count, 2)

    def test_ooxml_unique_ids_when_combining_drawings_and_bookmarks(self):
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls

        with tempfile.TemporaryDirectory() as tmp:
            tpl_path = os.path.join(tmp, "Mau_Co_Bookmark_Drawing.docx")
            out_file = os.path.join(tmp, "Gop_Sach.docx")
            _build_sample_exam(tpl_path)

            doc = Document(tpl_path)
            p = doc.paragraphs[2]._element
            # Inject a _GoBack bookmark, a named bookmark, and a wp:docPr with id="1"
            p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="0" w:name="_GoBack"/>'))
            p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="0"/>'))
            p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="7" w:name="bm_test"/>'))
            p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="7"/>'))
            p.append(
                parse_xml(
                    f'<w:r {nsdecls("w")}><w:drawing><wp:inline {nsdecls("wp")}>'
                    f'<wp:extent cx="100" cy="100"/><wp:docPr id="1" name="Pic1"/>'
                    f'</wp:inline></w:drawing></w:r>'
                )
            )
            doc.save(tpl_path)

            generate_exams(
                template_path=tpl_path,
                output_path=out_file,
                num_sets=3,
                mode="shuffle",
                start_code=101,
                seed=3,
            )
            res_doc = Document(out_file)
            body = res_doc._body._body
            docpr_ids = [
                n.get("id")
                for n in body.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr")
            ]
            self.assertEqual(len(docpr_ids), 3)
            self.assertEqual(len(set(docpr_ids)), 3)

            bm_names = [n.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}name") for n in body.iter("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}bookmarkStart")]
            self.assertNotIn("_GoBack", bm_names)
            self.assertEqual(len(bm_names), len(set(bm_names)))

    def test_two_parts_only_and_no_duplicates(self):
        with tempfile.TemporaryDirectory() as tmp:
            tpl_path = os.path.join(tmp, "Khung.docx")
            mc1 = os.path.join(tmp, "TN1.docx")
            mc2 = os.path.join(tmp, "TN2.docx")
            es1 = os.path.join(tmp, "TL1.docx")
            out_file = os.path.join(tmp, "De_2_Phan.docx")

            tpl = Document()
            tpl.add_paragraph("ĐỀ KIỂM TRA - Mã đề: 000")
            tpl.save(tpl_path)

            d1 = Document()
            d1.add_paragraph("Câu 1. Câu hỏi TN A?")
            d1.add_paragraph("A. 1")
            d1.add_paragraph("B. 2")
            d1.add_paragraph("Câu 2. Câu hỏi TN B?")
            d1.add_paragraph("A. 3")
            d1.add_paragraph("B. 4")
            d1.save(mc1)

            # mc2 has duplicate of Câu 1 from mc1 + 1 essay question accidentally placed in mc2
            d2 = Document()
            d2.add_paragraph("Câu 1. Câu hỏi TN A?")
            d2.add_paragraph("A. 1")
            d2.add_paragraph("B. 2")
            d2.add_paragraph("Câu 2. Câu tự luận lạc vào TN.")
            d2.save(mc2)

            de = Document()
            de.add_paragraph("Câu 1. Câu hỏi TL 1.")
            de.add_paragraph("Câu 2. Câu hỏi TL 1.")  # duplicate inside TL
            de.save(es1)

            res = generate_exams(
                template_path=tpl_path,
                output_path=out_file,
                num_sets=2,
                mode="shuffle",
                mc_bank_paths=[mc1, mc2],
                essay_bank_paths=[es1],
                seed=8,
            )
            # Only 2 unique MC + 1 unique TL = 3 questions total (no duplicates, no essay in MC)
            self.assertEqual(res["total_questions"], 3)
            out_doc = Document(out_file)
            texts = [p.text for p in out_doc.paragraphs if p.text.strip()]
            self.assertEqual(sum(1 for t in texts if "I. TRẮC NGHIỆM" in t), 2)
            self.assertEqual(sum(1 for t in texts if "II. TỰ LUẬN" in t), 2)
            self.assertFalse(any("lạc vào TN" in t for t in texts))


if __name__ == "__main__":
    unittest.main()
