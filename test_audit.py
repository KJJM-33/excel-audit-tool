"""
Pytest suite for the Excel Audit Tool core logic (audit.py).

Run from the project root:
    pytest
"""
from pathlib import Path

import openpyxl
import pytest

from audit import audit_workbook, create_marked_up_copy

SAMPLE = Path(__file__).parent / "sample_workbook.xlsx"


@pytest.fixture(scope="module")
def audited():
    """Run the audit once over the bundled sample workbook."""
    file_bytes = SAMPLE.read_bytes()
    wb, results = audit_workbook(file_bytes)
    return wb, results


def test_sheet_inventory(audited):
    """Sheet inventory lists every sheet with the expected schema and counts."""
    wb, results = audited
    sheets = results["sheets"]
    assert len(sheets) == len(wb.sheetnames)
    assert {s["Sheet"] for s in sheets} == set(wb.sheetnames)
    for row in sheets:
        # Required columns present and counts are sane (non-negative ints).
        for key in ("Sheet", "Used Rows", "Used Cols", "Formulas", "Values", "Blanks in Range"):
            assert key in row
        assert row["Used Rows"] >= 0
        assert row["Used Cols"] >= 0
        assert row["Formulas"] >= 0


def test_formula_extraction(audited):
    """Every extracted formula cell really holds a formula string in the workbook."""
    wb, results = audited
    formulas = results["formulas"]
    assert len(formulas) > 0, "sample workbook is expected to contain formulas"
    for f in formulas:
        cell = wb[f["Sheet"]][f["Cell"]]
        assert isinstance(cell.value, str) and cell.value.startswith("=")
        assert f["Formula"] == cell.value
    # Per-sheet formula counts in the inventory match the extracted rows.
    for s in results["sheets"]:
        extracted = sum(1 for f in formulas if f["Sheet"] == s["Sheet"])
        assert extracted == s["Formulas"]


def test_hardcode_detection(audited):
    """Flagged hardcodes are non-zero numbers adjacent to a formula cell."""
    wb, results = audited
    formula_coords = {(f["Sheet"], f["Cell"]) for f in results["formulas"]}
    for h in results["hardcodes"]:
        cell = wb[h["Sheet"]][h["Cell"]]
        assert isinstance(cell.value, (int, float)) and cell.value != 0
        ws = wb[h["Sheet"]]
        neighbours = [
            (cell.row - 1, cell.column),
            (cell.row + 1, cell.column),
            (cell.row, cell.column - 1),
            (cell.row, cell.column + 1),
        ]
        neighbour_coords = {
            (h["Sheet"], ws.cell(row=r, column=c).coordinate)
            for r, c in neighbours
            if r >= 1 and c >= 1
        }
        assert neighbour_coords & formula_coords, (
            f"hardcode {h['Cell']} has no adjacent formula cell"
        )


def test_marked_up_download_is_valid_xlsx(audited):
    """The colour-coded download is a re-openable workbook with the same sheets."""
    wb, results = audited
    marked = create_marked_up_copy(wb, results)
    assert isinstance(marked, bytes) and len(marked) > 0
    import io

    reopened = openpyxl.load_workbook(io.BytesIO(marked))
    assert reopened.sheetnames == wb.sheetnames
