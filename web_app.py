#!/usr/bin/env python3
"""Web UI local de upload Excel, preview va tai packing-label PDF."""

from __future__ import annotations

import os
import re
import tempfile
import time
import uuid
from pathlib import Path

from flask import Flask, abort, redirect, render_template_string, request, send_file, url_for
from werkzeug.utils import secure_filename

from generate_labels import (
    LABELS_PER_SHEET,
    LabelError,
    generate_pdf,
    read_label_rows,
    register_readable_fonts,
)


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output" / "web"
SAMPLE_FILE = BASE_DIR / "outputs" / "packing_label_tool" / "sample_input.xlsx"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
JOBS: dict[str, dict[str, object]] = {}

PAGE = """
<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Packing Label 4x6</title>
  <style>
    :root { color-scheme: light; --navy:#17365d; --blue:#2563eb; --line:#d9e2ef; }
    * { box-sizing: border-box; }
    body { margin:0; font-family:Arial, sans-serif; background:#f3f6fa; color:#172033; }
    .wrap { max-width:1050px; margin:34px auto; padding:0 20px; }
    .hero { background:linear-gradient(135deg,#17365d,#245b92); color:white; padding:26px 30px; border-radius:16px 16px 0 0; }
    .hero h1 { margin:0 0 8px; font-size:26px; }
    .hero p { margin:0; opacity:.88; }
    .panel { background:white; padding:26px 30px; border-radius:0 0 16px 16px; box-shadow:0 12px 35px rgba(23,54,93,.12); }
    .grid { display:grid; grid-template-columns:2fr 1fr; gap:18px; }
    label { display:block; font-weight:700; margin:0 0 8px; }
    input[type=file], input[type=number] { width:100%; padding:12px; border:1px solid var(--line); border-radius:9px; background:#fff; }
    .check { margin:20px 0; font-weight:400; }
    button, .button { display:inline-block; border:0; border-radius:9px; background:var(--blue); color:white; padding:12px 18px; font-weight:700; cursor:pointer; text-decoration:none; }
    .button.secondary { background:#e8eef7; color:#17365d; }
    .actions { display:flex; gap:10px; flex-wrap:wrap; align-items:center; }
    .note { margin-top:18px; color:#5a6678; font-size:14px; }
    .error { margin:0 0 18px; padding:12px 14px; background:#fff0f0; color:#a11313; border:1px solid #ffcaca; border-radius:9px; white-space:pre-wrap; }
    .success { margin:0 0 18px; padding:12px 14px; background:#eefbf2; color:#146c36; border:1px solid #bce8c9; border-radius:9px; }
    iframe { width:100%; height:720px; border:1px solid var(--line); border-radius:10px; margin-top:20px; background:#ddd; }
    @media (max-width:700px) { .grid { grid-template-columns:1fr; } iframe { height:600px; } }
  </style>
</head>
<body>
  <main class="wrap">
    <header class="hero">
      <h1>Packing Label 4x6 inch</h1>
      <p>Upload Excel, xem preview và tải một file PDF nhiều trang.</p>
    </header>
    <section class="panel">
      {% if error %}<div class="error">{{ error }}</div>{% endif %}
      {% if job_id %}
        <div class="success">Đã tạo thành công {{ page_count }} trang tem.</div>
        <div class="actions">
          <a class="button" href="{{ url_for('download_pdf', job_id=job_id) }}">Tải PDF</a>
          <a class="button secondary" href="{{ url_for('home') }}">Tạo file khác</a>
        </div>
        <iframe src="{{ url_for('preview_pdf', job_id=job_id) }}" title="PDF preview"></iframe>
      {% else %}
        <form method="post" enctype="multipart/form-data">
          <div class="grid">
            <div>
              <label for="excel_file">File Excel (.xlsx)</label>
              <input id="excel_file" name="excel_file" type="file" accept=".xlsx" required>
            </div>
            <div>
              <label for="blocks">Số block mỗi tem</label>
              <input id="blocks" name="blocks" type="number" min="1" max="8" value="{{ default_blocks }}" required>
            </div>
          </div>
          <label class="check"><input name="show_footer" type="checkbox"> Hiện dòng “Size: 4x6 in”</label>
          <div class="actions">
            <button type="submit">Tạo và xem PDF</button>
            {% if sample_exists %}<a class="button secondary" href="{{ url_for('sample_excel') }}">Tải Excel mẫu</a>{% endif %}
          </div>
        </form>
        <p class="note">Các cột chuẩn: From_Company, From_Address, PO_No, PKG_ID, SKU_No, SKU_Barcode, Quantity.</p>
      {% endif %}
    </section>
  </main>
</body>
</html>
"""


def cleanup_old_files(max_age_seconds: int = 24 * 60 * 60) -> None:
    cutoff = time.time() - max_age_seconds
    for path in OUTPUT_DIR.glob("packing_labels_*.pdf"):
        try:
            if path.stat().st_mtime < cutoff:
                path.unlink()
        except OSError:
            pass


def valid_job(job_id: str) -> Path:
    if not re.fullmatch(r"[0-9a-f]{32}", job_id):
        abort(404)
    path = OUTPUT_DIR / f"packing_labels_{job_id}.pdf"
    if not path.is_file():
        abort(404)
    return path


@app.route("/", methods=["GET", "POST"])
def home():
    cleanup_old_files()
    error = None
    if request.method == "POST":
        uploaded = request.files.get("excel_file")
        filename = secure_filename(uploaded.filename if uploaded else "")
        if not uploaded or not filename.lower().endswith(".xlsx"):
            error = "Vui lòng chọn đúng file Excel .xlsx."
        else:
            try:
                blocks = int(request.form.get("blocks", LABELS_PER_SHEET))
                if not 1 <= blocks <= 8:
                    raise LabelError("Số block phải từ 1 đến 8.")
                with tempfile.TemporaryDirectory(
                    prefix="packing_label_", ignore_cleanup_errors=True
                ) as temp_dir:
                    input_path = Path(temp_dir) / filename
                    uploaded.save(input_path)
                    uploaded.close()
                    rows = read_label_rows(input_path)
                    job_id = uuid.uuid4().hex
                    output_path = OUTPUT_DIR / f"packing_labels_{job_id}.pdf"
                    page_count = generate_pdf(
                        rows,
                        output_path,
                        labels_per_sheet=blocks,
                        show_size_footer="show_footer" in request.form,
                    )
                JOBS[job_id] = {"page_count": page_count, "created": time.time()}
                return redirect(url_for("result", job_id=job_id))
            except (LabelError, ValueError) as exc:
                error = str(exc)
            except Exception as exc:
                app.logger.exception("Khong the tao PDF")
                error = f"Không thể tạo PDF: {exc}"

    return render_template_string(
        PAGE,
        error=error,
        job_id=None,
        default_blocks=LABELS_PER_SHEET,
        sample_exists=SAMPLE_FILE.is_file(),
    )


@app.get("/result/<job_id>")
def result(job_id: str):
    valid_job(job_id)
    page_count = JOBS.get(job_id, {}).get("page_count", "nhiều")
    return render_template_string(
        PAGE,
        error=None,
        job_id=job_id,
        page_count=page_count,
        default_blocks=LABELS_PER_SHEET,
        sample_exists=SAMPLE_FILE.is_file(),
    )


@app.get("/preview/<job_id>")
def preview_pdf(job_id: str):
    return send_file(valid_job(job_id), mimetype="application/pdf", as_attachment=False)


@app.get("/download/<job_id>")
def download_pdf(job_id: str):
    return send_file(
        valid_job(job_id),
        mimetype="application/pdf",
        as_attachment=True,
        download_name="packing_labels.pdf",
    )


@app.get("/sample.xlsx")
def sample_excel():
    if not SAMPLE_FILE.is_file():
        abort(404)
    return send_file(SAMPLE_FILE, as_attachment=True, download_name="sample_input.xlsx")


if __name__ == "__main__":
    register_readable_fonts()
    app.run(
        host=os.getenv("WEB_HOST", "127.0.0.1"),
        port=int(os.getenv("WEB_PORT", "8501")),
        debug=False,
        threaded=True,
    )
