# Excel Audit Tool

---

## Constraint → KPI → Build (Audit: 2026-06-22)

**Binding constraint:** Feature sprawl before validation. The brief lists 6 features. Neither GOALS.md nor CLAUDE.md mentions a single real user. DataSnipper (category leader) has 600,000+ users across Deloitte, EY, KPMG and raised significant VC. Trying to match their feature set pre-validation is how tools die before launching.

The question this project has not yet answered: *who specifically is in pain, and what bad outcome are they trying to avoid?*

Most credible buyer: a management accountant who inherited an Excel workbook from a predecessor and needs to sign off on it before month-end. Their job is confident sign-off, not comprehensive audit. *"Is there anything in this workbook that will embarrass me?"* — that is the job to be done.

**The right KPI:** A finance professional, shown the tool for the first time against a workbook they already reviewed manually, identifies at least 3 errors they missed. Supporting data: 88–94% of spreadsheets contain errors (Tuck School / EuSpRIG, 2024). Manual review catches only ~50% of errors. The 50% gap is this tool's value proposition.

**Secondary KPI:** Time to audit a 10-sheet workbook under 2 minutes vs. 30+ minutes manually.

**Vanity metric to reject:** "Streamlit app launches without errors" and "freemium model with £29–£49 pricing." These are output metrics. The success metric is whether the tool surfaces errors a trained accountant missed.

**Build next (one feature only):**
1. Complete `create_marked_up_copy()` — yellow highlight for cells where a numeric literal appears within 3 rows/columns of a formula cell. This is hardcoded number detection. It is the highest-value, most unique feature. It surfaces the class of errors that experienced accountants miss most reliably.
2. Wire to Streamlit: upload workbook → download colour-coded copy.
3. Test against sample_workbook.xlsx.
4. Show to 3 real accountants. Record their reactions before building any other feature.

**Do not build the close checklist, blank cell heatmap, or formula extraction tab until hardcoded detection has been validated by real users.**

---

**Location:** `~/Claude/excel-audit-tool/`
**North star:** Standalone Streamlit app for accountants and finance teams — upload any Excel workbook and instantly receive a structured audit: hidden sheets, formula inventory, hardcoded number flags, blank cell heatmap, close checklist validation, and a downloadable colour-coded marked-up copy. NOT a Budget App feature — a separate commercial product.

## Why separate from Budget App
Budget App users are tracking personal finances. Excel Audit Tool users are accountants, FP&A analysts, and finance teams reviewing workbooks built by others. Different audience, different UX, different commercial model. The two share code (OpenPyXL) but are distinct products.

## Current sprint
- Nothing yet — project scaffolded from idea surfaced by ingest pipeline (2026-06-01)
- Decide: build as a portfolio piece first, or aim straight at a commercial product?

## Next up
- Build MVP: single-file Streamlit app, OpenPyXL backend
  - Sheet inventory (names, hidden status, row/col counts, formula count)
  - Formula extraction (sheet, cell, formula, cross-sheet flag)
  - Hardcoded number detection (near formulas = suspicious)
  - Blank cell report (inside used ranges)
  - Colour-coded marked-up download (blue = formula, yellow = hardcode, orange = blank)
- Add close checklist tab: define expected structure via config, validate against it
- Package as a shareable URL (Streamlit Cloud free tier or Railway)

## Blocked on
- Prioritisation: when does this slot in relative to Budget App and Finance Intelligence Automation?

## Monetisation angle
- Freemium Streamlit app: free for basic audit, paid for batch processing / API access / branded reports
- Sell to accounting firms, FP&A teams, finance consultants
- Portfolio demonstration: shows CIMA-relevant automation skill with a real, usable product
- Potential: white-label for accounting software vendors
