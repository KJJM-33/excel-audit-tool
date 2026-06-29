# excel-audit-tool — Excel Workbook Auditor

Standalone Streamlit product for accountants and FP&A teams. Upload any Excel workbook → instant structured audit with a colour-coded marked-up download. NOT a Budget App feature — separate commercial product, different audience.

## Run

```bash
cd ~/Claude/accounting-automations/excel-audit-tool && streamlit run app.py
```

## Status

- Project scaffolded from ingest pipeline idea (2026-06-01)
- MVP not yet built — see GOALS.md for sprint definition
- Decision pending: portfolio piece first or straight to commercial?

## Planned audit features

- Sheet inventory: names, hidden status, row/col counts, formula count
- Formula extraction: sheet, cell, formula text, cross-sheet reference flag
- Hardcoded number detection: numeric literals near formulas = suspicious
- Blank cell heatmap: gaps inside used ranges
- Close checklist validation: config-defined expected structure vs actual workbook
- Colour-coded download: blue = formula, yellow = hardcode, orange = blank

## Stack (planned)

- Streamlit (single-file MVP)
- OpenPyXL for workbook parsing
- Streamlit Cloud or Railway for hosting

## Audience

Accountants, FP&A analysts, finance teams reviewing workbooks built by others. Not personal finance users (that's Budget App).

## Monetisation angle

Freemium: free basic audit, paid for batch processing / API / branded reports. White-label potential for accounting software vendors.

## Do not

- Do not merge into Budget App — the audiences are incompatible
- Do not add personal finance features here
