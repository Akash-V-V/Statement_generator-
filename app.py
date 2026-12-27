"""Tiny upload page: pick many invoice .xlsx files, get one summary.xlsx back.
Optionally upload an existing summary to add the new invoices to it.
Run:  pip install flask openpyxl   then   python app.py   -> http://127.0.0.1:5000
"""
from flask import Flask, render_template_string, request, send_file

from extract_invoices import extract, to_bytes, update_summary

app = Flask(__name__)

PAGE = """
<!doctype html><title>Invoice extractor</title>
<body style="font-family:Arial;max-width:560px;margin:60px auto">
<h2>Invoice extractor</h2>
<form method="post" action="/extract" enctype="multipart/form-data">
  <p><b>1. Existing summary</b> (optional - new invoices get added to it)<br>
     <input type="file" name="existing" accept=".xlsx"></p>
  <p><b>2. New invoices</b> (select as many as you want)<br>
     <input type="file" name="files" accept=".xlsx" multiple required></p>
  <button type="submit">Extract &amp; download</button>
</form></body>
"""


@app.get("/")
def index():
    return render_template_string(PAGE)


@app.post("/extract")
def run():
    uploads = [f for f in request.files.getlist("files") if f.filename.lower().endswith(".xlsx")]
    if not uploads:
        return "No .xlsx invoices uploaded", 400
    existing = request.files.get("existing")
    existing = existing.stream if existing and existing.filename else None

    rows = [extract(f.stream, f.filename) for f in uploads]
    try:
        wb, _log = update_summary(rows, existing)
    except ValueError as exc:
        return str(exc), 400
    return send_file(
        to_bytes(wb),
        as_attachment=True,
        download_name="summary_updated.xlsx" if existing else "summary.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(debug=True)