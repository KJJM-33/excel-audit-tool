"""
Excel Audit Tool — core audit logic.

Pure openpyxl logic with no Streamlit dependency, so it can be imported and
unit-tested directly. `app.py` imports from here for the UI.
"""
import io

import openpyxl
from openpyxl.styles import PatternFill

FORMULA_FILL = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
HARDCODE_FILL = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
BLANK_FILL = PatternFill(start_color="FFD27F", end_color="FFD27F", fill_type="solid")


def audit_workbook(file_bytes: bytes) -> tuple[openpyxl.Workbook, dict]:
    """Parse workbook and return (wb, audit_results)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=False)

    sheets_rows = []
    formula_rows = []
    hardcode_rows = []
    blank_rows = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        is_hidden = ws.sheet_state != "visible"
        max_row = ws.max_row or 0
        max_col = ws.max_column or 0

        formula_cells: set[tuple[int, int]] = set()
        formula_count = 0
        value_count = 0

        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                if cell.value is None:
                    blank_rows.append(
                        {"Sheet": sheet_name, "Cell": cell.coordinate, "Row": cell.row, "Column": cell.column}
                    )
                elif isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
                    formula_cells.add((cell.row, cell.column))
                    cross_sheet = "!" in cell.value
                    formula_rows.append(
                        {
                            "Sheet": sheet_name,
                            "Cell": cell.coordinate,
                            "Formula": cell.value,
                            "Cross-Sheet Ref": "Yes" if cross_sheet else "",
                        }
                    )
                else:
                    value_count += 1

        # Hardcoded numbers: non-zero numeric values adjacent to a formula cell
        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                if isinstance(cell.value, (int, float)) and cell.value != 0:
                    neighbours = [
                        (cell.row - 1, cell.column),
                        (cell.row + 1, cell.column),
                        (cell.row, cell.column - 1),
                        (cell.row, cell.column + 1),
                    ]
                    if any(n in formula_cells for n in neighbours):
                        hardcode_rows.append(
                            {
                                "Sheet": sheet_name,
                                "Cell": cell.coordinate,
                                "Value": cell.value,
                                "Risk": "Adjacent to formula",
                            }
                        )

        sheets_rows.append(
            {
                "Sheet": sheet_name,
                "Hidden": "Yes" if is_hidden else "",
                "Used Rows": max_row,
                "Used Cols": max_col,
                "Formulas": formula_count,
                "Values": value_count,
                "Blanks in Range": len([b for b in blank_rows if b["Sheet"] == sheet_name]),
            }
        )

    return wb, {
        "sheets": sheets_rows,
        "formulas": formula_rows,
        "hardcodes": hardcode_rows,
        "blanks": blank_rows,
    }


def create_marked_up_copy(wb: openpyxl.Workbook, results: dict) -> bytes:
    """Return a copy of the workbook with colour-coded cells as bytes."""
    formula_keys = {(r["Sheet"], r["Cell"]) for r in results["formulas"]}
    hardcode_keys = {(r["Sheet"], r["Cell"]) for r in results["hardcodes"]}
    blank_keys = {(r["Sheet"], r["Cell"]) for r in results["blanks"]}

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row in ws.iter_rows():
            for cell in row:
                key = (sheet_name, cell.coordinate)
                if key in formula_keys:
                    cell.fill = FORMULA_FILL
                elif key in hardcode_keys:
                    cell.fill = HARDCODE_FILL
                elif key in blank_keys:
                    cell.fill = BLANK_FILL

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
