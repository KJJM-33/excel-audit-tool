# Excel Audit Tool

Upload any Excel workbook and get an instant structured audit — hidden sheets, formula inventory, hardcoded number flags, blank cell heatmap, and a colour-coded marked-up download.

Built for accountants and FP&A analysts who inherit Excel models built by someone else and need to understand them fast.

## What it audits

| Check | What it flags |
|-------|--------------|
| Sheet inventory | All sheets (including hidden), row/col counts, formula count per sheet |
| Formula extraction | Every formula — cell reference, formula text, cross-sheet dependency flag |
| Hardcoded numbers | Numeric literals sitting adjacent to formulas — high risk for model errors |
| Blank cell heatmap | Gaps inside used ranges that break lookups and SUM ranges silently |

**Output:** colour-coded Excel download — blue = formula, yellow = hardcoded number, orange = blank gap.

## Stack

- Python + Streamlit (single-file MVP), audit logic in `audit.py`
- OpenPyXL for workbook parsing
- Deployable to Streamlit Cloud (free tier)

## Run

```bash
cd ~/Claude/accounting-automations/excel-audit-tool
conda run -n base streamlit run app.py
```

Run tests:

```bash
cd ~/Claude/accounting-automations/excel-audit-tool
conda run -n base pytest
```

## Status

MVP built and tested. Upload a workbook to see the 5-tab audit (Sheet Inventory, Formulas, Hardcoded Numbers, Blank Cells, Download). `audit.py` holds the importable audit logic, covered by 4 pytest tests in `test_audit.py`. Verified end-to-end on `sample_workbook.xlsx` (2 sheets, 11 formulas, 7 hardcodes, 9 blanks). Next: GitHub push (see [GOALS.md](GOALS.md)).

## Part of

[accounting-automations](../) — public portfolio of finance automation tools by a CIMA management accountant.

## GitHub Topics

Suggested repository topics (set these on the GitHub repo once created):

`python` `finance` `accounting` `automation` `streamlit` `openpyxl` `excel` `audit` `spreadsheet`
