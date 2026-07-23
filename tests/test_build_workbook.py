"""Structural tests for the generated workbook.

openpyxl reads formula *text*, not the values Excel would compute on
open — there's no calculation engine here, so these tests check the
workbook's structure and formula strings, not the numbers a real Excel
session would produce. Runs against the real data/ CSVs (via
generate_messy_data, fixed seed) so it's exercising the true pipeline,
not a hand-picked fixture.
"""

from __future__ import annotations

import openpyxl
import pytest

from src import build_workbook as bw
from src import generate_messy_data as gen


@pytest.fixture(scope="module")
def workbook_path(tmp_path_factory):
    data_dir = tmp_path_factory.mktemp("data")
    out_path = tmp_path_factory.mktemp("out") / "retail_sales_analysis.xlsx"

    orig_data_dir, orig_output = gen.DATA_DIR, bw.OUTPUT_PATH
    gen.DATA_DIR = data_dir
    bw.DATA_DIR = data_dir
    bw.OUTPUT_PATH = out_path
    try:
        gen.generate(seed=gen.RNG_SEED, n_orders=300)
        bw.build()
    finally:
        gen.DATA_DIR = orig_data_dir
        bw.OUTPUT_PATH = orig_output

    return out_path


@pytest.fixture(scope="module")
def wb(workbook_path):
    return openpyxl.load_workbook(workbook_path)


def test_all_expected_sheets_exist(wb):
    assert wb.sheetnames == [
        "Raw_Data",
        "Lookup_Products",
        "Lookup_Branches",
        "Cleaned_Data",
        "New_Order_Entry",
        "PivotTable_TODO",
    ]


def test_raw_data_row_count_matches_generated_csv(wb, workbook_path):
    ws = wb["Raw_Data"]
    # 300 base rows + 25 injected duplicates + header.
    assert ws.max_row == 300 + 25 + 1


def test_lookup_tables_are_registered_as_excel_tables(wb):
    products_ws = wb["Lookup_Products"]
    branches_ws = wb["Lookup_Branches"]
    assert "tblProducts" in products_ws.tables
    assert "tblBranches" in branches_ws.tables
    assert products_ws.tables["tblProducts"].ref == f"A1:D{len(gen.PRODUCTS) + 1}"
    assert branches_ws.tables["tblBranches"].ref == f"A1:C{len(gen.BRANCHES) + 1}"


def test_cleaned_data_headers(wb):
    ws = wb["Cleaned_Data"]
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    assert headers == [
        "order_id",
        "order_date_clean",
        "customer_name_clean",
        "product_id",
        "product_name",
        "category",
        "branch_code_clean",
        "branch_name_clean",
        "quantity_clean",
        "unit_price_clean",
        "line_total",
        "data_quality_flag",
    ]


def test_cleaned_data_row_count_matches_raw_data(wb):
    raw_ws = wb["Raw_Data"]
    cleaned_ws = wb["Cleaned_Data"]
    assert cleaned_ws.max_row == raw_ws.max_row


def test_cleaned_data_formulas_reference_correct_row(wb):
    ws = wb["Cleaned_Data"]
    row10 = list(ws.iter_rows(min_row=10, max_row=10))[0]
    for cell in row10:
        if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
            assert "10" in cell.value, f"{cell.coordinate} formula doesn't reference row 10"


def test_cleaned_data_formulas_use_xlookup_and_iferror(wb):
    ws = wb["Cleaned_Data"]
    row2 = {cell.column_letter: cell.value for cell in next(ws.iter_rows(min_row=2, max_row=2))}
    assert "XLOOKUP" in row2["E"]  # product_name
    assert "XLOOKUP" in row2["F"]  # category
    assert "XLOOKUP" in row2["G"]  # branch_code_clean fallback
    assert all("IFERROR" in row2[col] for col in ("B", "E", "F", "G", "J", "K"))


def test_data_quality_flag_formula_checks_all_failure_modes(wb):
    ws = wb["Cleaned_Data"]
    formula = ws.cell(row=2, column=12).value
    for token in ("MISSING", "UNMATCHED", "UNPARSEABLE", "REVIEW", "OK"):
        assert token in formula


def test_conditional_formatting_rules_present_on_cleaned_data(wb):
    ws = wb["Cleaned_Data"]
    ranges = [str(r) for r in ws.conditional_formatting._cf_rules.keys()]
    # One rule for negative/zero unit price, one for negative/zero quantity,
    # plus one per lookup/parse column that can fall back to a sentinel value.
    assert len(ranges) >= 3


def test_new_order_entry_has_category_and_branch_dropdowns(wb):
    ws = wb["New_Order_Entry"]
    validations = {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}
    assert any("E3" in ref for ref in validations)
    assert any("G3" in ref for ref in validations)

    category_dv = next(dv for ref, dv in validations.items() if "E3" in ref)
    branch_dv = next(dv for ref, dv in validations.items() if "G3" in ref)
    assert category_dv.type == "list"
    assert branch_dv.type == "list"

    expected_categories = sorted({p[2] for p in gen.PRODUCTS})
    for cat in expected_categories:
        assert cat in category_dv.formula1
    for branch in gen.BRANCHES:
        assert branch[1] in branch_dv.formula1


def test_pivot_todo_sheet_documents_manual_steps(wb):
    ws = wb["PivotTable_TODO"]
    all_text = " ".join(
        str(c.value) for row in ws.iter_rows() for c in row if c.value is not None
    )
    assert "PivotTable" in all_text
    assert "Slicer" in all_text or "Timeline" in all_text
