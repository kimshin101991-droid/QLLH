# -*- coding: utf-8 -*-
"""
1-Click Flask Web Application for assembling weekly Word lesson plans (.docx)
modeled after Week 1 and ordered Monday -> Friday per Week N Lịch báo giảng.
"""

import os
import re
import sys
import threading
import uuid
import webbrowser
from typing import List

from flask import Flask, jsonify, render_template, request, send_file

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from core.docx_merger import (
    build_weekly_docx,
    extract_lessons_from_docx,
    match_timetable_to_lessons,
    parse_lich_bao_giang,
)

UPLOAD_DIR = os.path.join(BASE_DIR, "data", "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

DEFAULT_TEMPLATE_PATH = r"C:\Users\kimsh\Documents\TUAN 1 - 2026-2027.docx"
DEFAULT_DOCS_DIR = r"C:\Users\kimsh\Documents"
_SUBJ_CANDIDATES = [
    r"C:\Users\kimsh\Documents\26.27 Giáo án word 4 HT",
    r"C:\Users\kimsh\Downloads\26.27 Giáo án word 4 HT",
]
DEFAULT_SUBJECTS_ROOT = next((p for p in _SUBJ_CANDIDATES if os.path.isdir(p)), _SUBJ_CANDIDATES[0])

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 128 * 1024 * 1024  # 128 MB


def find_subject_files_for_week(root_dir: str, week_num: int) -> List[str]:
    if not os.path.isdir(root_dir):
        return []
    pat = re.compile(rf"(?:tuần|tuan)\s*0?{week_num}(?:\D|$)", re.IGNORECASE)
    found = []
    for root, _, files in os.walk(root_dir):
        for f in files:
            if f.lower().endswith(".docx") and not f.startswith("~$") and pat.search(f):
                found.append(os.path.join(root, f))
    return sorted(found)


@app.route("/")
def index():
    return render_template(
        "index.html",
        default_template=DEFAULT_TEMPLATE_PATH,
        default_docs_dir=DEFAULT_DOCS_DIR,
        default_subjects_root=DEFAULT_SUBJECTS_ROOT,
    )


@app.route("/api/scan_week", methods=["GET"])
def api_scan_week():
    week_num = int(request.args.get("week", "2"))
    docs_dir = request.args.get("docs_dir", DEFAULT_DOCS_DIR).strip() or DEFAULT_DOCS_DIR
    subjects_root = request.args.get("subjects_root", DEFAULT_SUBJECTS_ROOT).strip() or DEFAULT_SUBJECTS_ROOT
    template_path = request.args.get("template_path", DEFAULT_TEMPLATE_PATH).strip() or DEFAULT_TEMPLATE_PATH

    lbg_path = os.path.join(docs_dir, f"TUAN {week_num} - 2026-2027.docx")
    subject_files = find_subject_files_for_week(subjects_root, week_num)

    return jsonify(
        {
            "week": week_num,
            "template_path": template_path,
            "template_exists": os.path.exists(template_path),
            "lbg_path": lbg_path,
            "lbg_exists": os.path.exists(lbg_path),
            "subject_files": [
                {"name": os.path.basename(p), "path": p} for p in subject_files
            ],
        }
    )


@app.route("/api/generate_local", methods=["POST"])
def api_generate_local():
    data = request.get_json(force=True) or {}
    week_num = int(data.get("week", 2))
    template_path = (data.get("template_path") or DEFAULT_TEMPLATE_PATH).strip()
    lbg_path = (data.get("lbg_path") or os.path.join(DEFAULT_DOCS_DIR, f"TUAN {week_num} - 2026-2027.docx")).strip()
    subjects_root = (data.get("subjects_root") or DEFAULT_SUBJECTS_ROOT).strip()

    include_dao_duc = bool(data.get("include_dao_duc", False))
    normalize_headers = bool(data.get("normalize_headers", True))
    include_appendix = bool(data.get("include_appendix", True))
    fix_tkb = bool(data.get("fix_tkb", False))
    save_to_documents = bool(data.get("save_to_documents", False))

    if not os.path.exists(template_path):
        return jsonify({"error": f"Không tìm thấy file mẫu Tuần 1: {template_path}"}), 400
    if not os.path.exists(lbg_path):
        return jsonify({"error": f"Không tìm thấy file Lịch báo giảng Tuần {week_num}: {lbg_path}"}), 400

    subject_files = find_subject_files_for_week(subjects_root, week_num)
    if not subject_files:
        return jsonify({"error": f"Không tìm thấy file giáo án môn học Tuần {week_num} trong: {subjects_root}"}), 400

    out_filename = f"TUAN {week_num} - 2026-2027 (Hoan Chinh).docx"
    out_path = os.path.join(OUTPUT_DIR, out_filename)

    res = build_weekly_docx(
        template_week1_path=template_path,
        lbg_week_path=lbg_path,
        subject_files=subject_files,
        output_path=out_path,
        include_dao_duc_even_if_gvbm=include_dao_duc,
        normalize_headers=normalize_headers,
        include_appendix=include_appendix,
        fix_timetable_mismatches=fix_tkb,
    )

    docs_copy = ""
    if save_to_documents and os.path.isdir(DEFAULT_DOCS_DIR):
        docs_copy = os.path.join(DEFAULT_DOCS_DIR, out_filename)
        with open(out_path, "rb") as rf, open(docs_copy, "wb") as wf:
            wf.write(rf.read())

    res["download_url"] = f"/api/download/{out_filename}"
    res["filename"] = out_filename
    res["docs_copy_path"] = docs_copy
    return jsonify(res)


@app.route("/api/generate_upload", methods=["POST"])
def api_generate_upload():
    session_id = uuid.uuid4().hex[:10]
    sess_dir = os.path.join(UPLOAD_DIR, session_id)
    os.makedirs(sess_dir, exist_ok=True)

    f_tpl = request.files.get("template_file")
    f_lbg = request.files.get("lbg_file")
    f_subjects = request.files.getlist("subject_files")

    if f_tpl and f_tpl.filename:
        tpl_path = os.path.join(sess_dir, f"tpl_{os.path.basename(f_tpl.filename)}")
        f_tpl.save(tpl_path)
    elif os.path.exists(DEFAULT_TEMPLATE_PATH):
        tpl_path = DEFAULT_TEMPLATE_PATH
    else:
        return jsonify({"error": "Vui lòng chọn file Word mẫu Tuần 1 (.docx)"}), 400

    if not f_lbg or not f_lbg.filename:
        return jsonify({"error": "Vui lòng chọn file Word Lịch báo giảng Tuần cần ghép (.docx)"}), 400
    lbg_path = os.path.join(sess_dir, f"lbg_{os.path.basename(f_lbg.filename)}")
    f_lbg.save(lbg_path)

    subject_paths: List[str] = []
    for f in f_subjects:
        if f and f.filename and f.filename.lower().endswith(".docx"):
            sp = os.path.join(sess_dir, os.path.basename(f.filename))
            f.save(sp)
            subject_paths.append(sp)

    if not subject_paths:
        return jsonify({"error": "Vui lòng chọn ít nhất 1 file Word môn học (.docx)"}), 400

    include_dao_duc = request.form.get("include_dao_duc", "false").lower() == "true"
    normalize_headers = request.form.get("normalize_headers", "true").lower() == "true"
    include_appendix = request.form.get("include_appendix", "true").lower() == "true"
    fix_tkb = request.form.get("fix_tkb", "false").lower() == "true"

    base_lbg_name = os.path.splitext(os.path.basename(f_lbg.filename))[0]
    out_filename = f"{base_lbg_name}_AUTO_{session_id[:6]}.docx"
    out_path = os.path.join(OUTPUT_DIR, out_filename)

    res = build_weekly_docx(
        template_week1_path=tpl_path,
        lbg_week_path=lbg_path,
        subject_files=subject_paths,
        output_path=out_path,
        include_dao_duc_even_if_gvbm=include_dao_duc,
        normalize_headers=normalize_headers,
        include_appendix=include_appendix,
        fix_timetable_mismatches=fix_tkb,
    )
    res["download_url"] = f"/api/download/{out_filename}"
    res["filename"] = out_filename
    return jsonify(res)


@app.route("/api/download/<path:filename>")
def api_download(filename: str):
    safe_name = os.path.basename(filename)
    full_path = os.path.join(OUTPUT_DIR, safe_name)
    if not os.path.exists(full_path):
        return "Không tìm thấy file", 404
    return send_file(full_path, as_attachment=True, download_name=safe_name)


def open_browser():
    webbrowser.open("http://127.0.0.1:5055")


if __name__ == "__main__":
    if os.environ.get("NO_BROWSER") != "1":
        threading.Timer(1.0, open_browser).start()
    app.run(host="127.0.0.1", port=5055, debug=False)
