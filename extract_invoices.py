"""Extract company / invoice no / subtotal / VAT / total from invoice .xlsx files
and write them into one summary workbook - new, or added to an existing one.

CLI:
  python extract_invoices.py invoices/ -o summary.xlsx                    (new summary)
  python extract_invoices.py invoices/ -a summary.xlsx -o updated.xlsx    (add to existing)
"""
import re
import sys
from io import BytesIO
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

COLUMNS = ["company", "warehouse_no", "invoice_no", "subtotal", "vat", "total"]   # what goes in the summary
META = ["source_file", "status"]                                   # only used for the "Last run" sheet
SHEET = "Invoices"
LOG_SHEET = "Last run"


# ---------------------------------------------------------------- extraction
# Loose on purpose: 1815-2026_AUG_INV_ALRAWAIS_GOLD_FZC_Q3-43.xlsx, but also spaces instead of "_",
# a full month name, lower case, or a trailing " (1)" from a duplicate download.
FILENAME_RE = re.compile(
    r"^\s*(\d+)\s*[-/_]\s*(\d{4})[\s_-]+([A-Za-z]{3,9})[\s_-]+INV[\s_-]+(.+?)[\s_-]+([A-Za-z]+\d*-\d+)"
    r"\s*(?:\(\d+\)|[-_ ]?copy)?\s*$",
    re.I,
)


def _from_filename(name):
    m = FILENAME_RE.match(Path(name).stem)
    if not m:
        return {}
    inv_no, year, _month, company, unit = m.groups()
    return {
        "company": re.sub(r"[\s_]+", " ", company).strip(),
        "warehouse_no": unit.upper(),
        "invoice_no": f"{inv_no}/{year}",
    }


def _from_sheet(ws):
    """Same three fields read from the invoice text itself (used when the filename doesn't give them):
    company = first line under 'TAX INVOICE' (skipping the TRN line), warehouse = 'SAIF ZONE : X',
    invoice no = the 'INV 1815/2026' reference."""
    found, after_title = {}, False
    for r in ws.iter_rows():
        cells = [str(c.value).strip() for c in r if isinstance(c.value, str) and c.value.strip()]
        for text in cells:
            w = re.search(r"SAIF\s*ZONE\s*:\s*(\S+)", text, re.I)
            if w:
                found.setdefault("warehouse_no", w.group(1).upper())
            i = re.search(r"INV\D*?(\d+)\s*/\s*(\d{4})", text, re.I)
            if i:
                found.setdefault("invoice_no", f"{i.group(1)}/{i.group(2)}")
        if not cells:
            continue
        if not after_title:
            after_title = "TAX INVOICE" in cells[0].upper()
        elif "company" not in found and not cells[0].upper().startswith("TRN"):
            found["company"] = re.sub(r"\s+", " ", cells[0])
    return found


def extract(source, name):
    """source: path or file-like object. name: original file name."""
    row = {c: None for c in COLUMNS + META}
    row["source_file"] = name
    problems = []

    row.update(_from_filename(name))

    try:
        # data_only=True -> the calculated values of the formulas, not the formulas
        ws = openpyxl.load_workbook(source, data_only=True).active
    except Exception as exc:
        row["status"] = f"cannot open file ({exc.__class__.__name__})"
        return row

    for k, v in _from_sheet(ws).items():   # fill whatever the filename didn't give
        if row[k] is None:
            row[k] = v

    for r in ws.iter_rows():
        text = " ".join(str(c.value) for c in r if isinstance(c.value, str)).upper()
        nums = [c.value for c in r if isinstance(c.value, (int, float))]
        if not nums:
            continue
        if "SUB TOTAL" in text:
            row["subtotal"] = nums[-1]
        elif text.strip().startswith("VAT"):
            row["vat"] = nums[-1]
        elif "TOTAL AMOUNT" in text:
            row["total"] = nums[-1]

    missing = [k for k in COLUMNS if row[k] is None]
    if missing:
        problems.append("not found: " + ", ".join(missing))
    elif abs(row["subtotal"] + row["vat"] - row["total"]) > 0.01:
        problems.append("subtotal + vat does not equal total")

    row["status"] = "; ".join(problems) if problems else "OK"
    return row


# ------------------------------------------------------------- summary sheet
def _key(company, invoice_no):
    """Identity of an invoice, used to skip ones already in the summary."""
    return (str(company).strip().upper(), str(invoice_no).strip())


def _style_data_row(ws, r, problem=False):
    for c in range(1, len(COLUMNS) + 1):
        cell = ws.cell(r, c)
        cell.font = Font(name="Arial", size=10)
        if c in (4, 5, 6):
            cell.number_format = "#,##0.00"
        if problem:  # yellow row = something couldn't be read, see the "Last run" sheet
            cell.fill = PatternFill("solid", fgColor="FFF2CC")


def _write_total_row(ws, r, first_data, last_data):
    ws.cell(r, 1, "TOTAL")
    for c, letter in ((4, "D"), (5, "E"), (6, "F")):
        ws.cell(r, c, f"=SUM({letter}{first_data}:{letter}{last_data})")
        ws.cell(r, c).number_format = "#,##0.00"
    for c in range(1, len(COLUMNS) + 1):
        ws.cell(r, c).font = Font(name="Arial", size=10, bold=True)


def _new_workbook():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    ws.append(COLUMNS)
    for c in ws[1]:
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
    ws["A2"] = "TOTAL"  # total row lives under the data; rows are inserted above it
    for col, width in zip("ABCDEF", (30, 14, 14, 12, 12, 12)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    return wb


def update_summary(rows, existing=None):
    """Add `rows` to a summary workbook. `existing` = path / file object of a
    previous summary made by this tool, or None to start a new one.
    Returns (workbook, log) where log is a list of (source_file, result)."""
    if existing is None:
        wb = _new_workbook()
    else:
        wb = openpyxl.load_workbook(existing)  # keep formulas
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.active

    if [c.value for c in ws[1]][: len(COLUMNS)] != COLUMNS:
        raise ValueError(
            "That file isn't a summary made by this tool - the header row must be: "
            + ", ".join(COLUMNS)
        )

    total_row = next(
        (r for r in range(2, ws.max_row + 1)
         if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL"),
        None,
    )
    last_data = (total_row - 1) if total_row else ws.max_row

    seen = set()
    for r in range(2, last_data + 1):
        company, inv = ws.cell(r, 1).value, ws.cell(r, 3).value
        if company and inv:
            seen.add(_key(company, inv))

    log, new_rows = [], []
    for row in rows:
        # invoices whose company/number couldn't be read are only de-duplicated within this batch
        k = _key(row["company"], row["invoice_no"]) if row["company"] and row["invoice_no"] \
            else ("file", row["source_file"].lower())
        if k in seen:
            log.append((row["source_file"], "skipped - already in the summary", ""))
        else:
            seen.add(k)
            new_rows.append(row)
            note = "" if row["status"] == "OK" else row["status"]
            log.append((row["source_file"], "added", note))

    n = len(new_rows)
    insert_at = total_row if total_row else last_data + 1
    if total_row and n:
        ws.insert_rows(total_row, amount=n)
    for i, row in enumerate(new_rows):
        r = insert_at + i
        for c, col in enumerate(COLUMNS, start=1):
            ws.cell(r, c, row[col])
        _style_data_row(ws, r, problem=row["status"] != "OK")

    new_last = last_data + n
    _write_total_row(ws, new_last + 1, 2, max(new_last, 2))
    ws.auto_filter.ref = f"A1:F{new_last}"

    if LOG_SHEET in wb.sheetnames:
        del wb[LOG_SHEET]
    lg = wb.create_sheet(LOG_SHEET)
    lg.append(["source_file", "result", "notes"])
    for c in lg[1]:
        c.font = Font(name="Arial", size=10, bold=True)
    for entry in log:
        lg.append(list(entry))
    for row in lg.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name="Arial", size=10)
    lg.column_dimensions["A"].width = 48
    lg.column_dimensions["B"].width = 36
    lg.column_dimensions["C"].width = 44
    wb.active = wb.sheetnames.index(SHEET)
    return wb, log


def to_bytes(wb):
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ----------------------------------------------------------------------- CLI
if __name__ == "__main__":
    args = sys.argv[1:]

    def take(flag):
        if flag in args:
            i = args.index(flag)
            val = args[i + 1]
            del args[i:i + 2]
            return val

    out, existing = take("-o"), take("-a")
    if out is None:
        out = f"{Path(existing).stem}_updated.xlsx" if existing else "summary.xlsx"

    files = []
    for a in args:
        p = Path(a)
        files += sorted(p.glob("*.xlsx")) if p.is_dir() else [p]
    skip = {Path(out).resolve()} | ({Path(existing).resolve()} if existing else set())
    files = [f for f in files if not f.name.startswith("~$") and f.resolve() not in skip]

    rows = [extract(f, f.name) for f in files]
    wb, log = update_summary(rows, existing)
    wb.save(out)
    print(f"{sum(r == 'added' for _, r, _ in log)} added, "
          f"{sum(r != 'added' for _, r, _ in log)} skipped -> {out}")
    for name, result, note in log:
        print(" ", name, "|", result, "|", note)