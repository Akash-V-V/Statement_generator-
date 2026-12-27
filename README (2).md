# Invoice Extractor

Extracts key details from many invoice Excel files at once and collects them into a single summary workbook. New invoices can be added to an existing summary, and duplicates are skipped automatically.

## What it extracts

| Field | Source |
|---|---|
| `company` | Invoice filename (falls back to the invoice text) |
| `warehouse_no` | Invoice filename (falls back to the "SAIF ZONE" line) |
| `invoice_no` | Invoice filename (falls back to the `INV 1815/2026` reference) |
| `subtotal`, `vat`, `total` | Located by their labels in the sheet, so row positions can vary |

Example: `1815-2026_AUG_INV_ALRAWAIS_GOLD_FZC_Q3-43.xlsx` becomes

```json
{"company": "ALRAWAIS GOLD FZC", "warehouse_no": "Q3-43", "invoice_no": "1815/2026", "subtotal": 600, "vat": 30, "total": 630}
```

## Features

- Upload multiple invoices in one go
- Add new invoices to an existing summary file
- Skips invoices already in the summary (same company + invoice number)
- Totals row with live Excel formulas
- Unreadable fields are highlighted, and a `Last run` sheet records what was added, skipped, or needs checking

## Setup

```bash
pip install -r requirements.txt
```

## Usage

**Web upload page**

```bash
python app.py
```

Open http://127.0.0.1:5000, optionally choose an existing summary, select the new invoices, and download the updated `summary.xlsx`.

**Command line**

```bash
# new summary from a folder of invoices
python extract_invoices.py invoices/ -o summary.xlsx

# add new invoices to an existing summary
python extract_invoices.py new_invoices/ -a summary.xlsx -o summary_updated.xlsx
```

## Project structure

```
extract_invoices.py   # extraction + summary workbook logic (also the CLI)
app.py                # Flask upload page
requirements.txt
```

## Tech

Python, Flask, openpyxl
