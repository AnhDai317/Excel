#!/usr/bin/env python3
"""Web UI local de upload Excel, preview va tai packing-label PDF."""

from __future__ import annotations

import io
import os
import tempfile
from pathlib import Path

from flask import Flask, abort, render_template_string, request, send_file, url_for
from werkzeug.utils import secure_filename

from generate_labels import (
    LABELS_PER_SHEET,
    LabelError,
    generate_pdf,
    read_label_rows,
    register_readable_fonts,
)


BASE_DIR = Path(__file__).resolve().parent
SAMPLE_FILE = BASE_DIR / "outputs" / "packing_label_tool" / "sample_input.xlsx"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
register_readable_fonts()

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
    @media (max-width:700px) { .grid { grid-template-columns:1fr; } }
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
        <form action="{{ url_for('generate') }}" method="post" enctype="multipart/form-data" target="_blank">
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
            <button type="submit">Tạo / mở PDF</button>
            {% if sample_exists %}<a class="button secondary" href="{{ url_for('sample_excel') }}">Tải Excel mẫu</a>{% endif %}
          </div>
        </form>
        <p class="note">PDF sẽ mở trong tab mới; dùng nút Download của trình xem PDF để tải file. Các cột chuẩn: From_Company, From_Address, PO_No, PKG_ID, SKU_No, SKU_Barcode, Quantity.</p>
    </section>
  </main>
</body>
</html>
"""


@app.get("/")
def home():
    return render_template_string(
        PAGE,
        error=None,
        default_blocks=LABELS_PER_SHEET,
        sample_exists=SAMPLE_FILE.is_file(),
    )


@app.post("/generate")
def generate():
    uploaded = request.files.get("excel_file")
    raw_filename = uploaded.filename if uploaded else ""
    if not uploaded or not raw_filename.lower().endswith(".xlsx"):
        return render_template_string(
            PAGE,
            error="Vui lòng chọn đúng file Excel .xlsx.",
            default_blocks=LABELS_PER_SHEET,
            sample_exists=SAMPLE_FILE.is_file(),
        ), 400

    try:
        blocks = int(request.form.get("blocks", LABELS_PER_SHEET))
        if not 1 <= blocks <= 8:
            raise LabelError("Số block phải từ 1 đến 8.")

        filename = secure_filename(raw_filename) or "upload.xlsx"
        # TemporaryDirectory nam trong /tmp tren Vercel. PDF duoc tra ve ngay
        # trong cung request, khong phu thuoc filesystem/RAM giua cac function.
        with tempfile.TemporaryDirectory(
            prefix="packing_label_", ignore_cleanup_errors=True
        ) as temp_dir:
            input_path = Path(temp_dir) / filename
            output_path = Path(temp_dir) / "packing_labels.pdf"
            uploaded.save(input_path)
            uploaded.close()
            rows = read_label_rows(input_path)
            page_count = generate_pdf(
                rows,
                output_path,
                labels_per_sheet=blocks,
                show_size_footer="show_footer" in request.form,
            )
            pdf_bytes = output_path.read_bytes()

        response = send_file(
            io.BytesIO(pdf_bytes),
            mimetype="application/pdf",
            as_attachment=False,
            download_name="packing_labels.pdf",
        )
        response.headers["X-Label-Page-Count"] = str(page_count)
        return response
    except (LabelError, ValueError) as exc:
        return render_template_string(
            PAGE,
            error=str(exc),
            default_blocks=LABELS_PER_SHEET,
            sample_exists=SAMPLE_FILE.is_file(),
        ), 400
    except Exception as exc:
        app.logger.exception("Khong the tao PDF")
        return render_template_string(
            PAGE,
            error=f"Không thể tạo PDF: {exc}",
            default_blocks=LABELS_PER_SHEET,
            sample_exists=SAMPLE_FILE.is_file(),
        ), 500


@app.get("/sample.xlsx")
def sample_excel():
    if not SAMPLE_FILE.is_file():
        abort(404)
    return send_file(SAMPLE_FILE, as_attachment=True, download_name="sample_input.xlsx")


if __name__ == "__main__":
    app.run(
        host=os.getenv("WEB_HOST", "127.0.0.1"),
        port=int(os.getenv("WEB_PORT", "8501")),
        debug=False,
        threaded=True,
    )
