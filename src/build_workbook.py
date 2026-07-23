"""Assemble retail_sales_analysis.xlsx from the generated CSVs.

Everything on ``Cleaned_Data`` is a REAL Excel formula referencing
``Raw_Data``/``Lookup_Products``/``Lookup_Branches`` row-by-row — this
script does not pre-compute cleaned values in Python. Excel (or any
spreadsheet engine that opens the file) evaluates them on open.

Formula design notes (see README's Technical Notes for the full writeup):

* Dates: the generator always zero-pads day/month/year fields, so a
  fixed-position LEFT/MID/RIGHT parse can disambiguate DD/MM/YYYY from
  MM-DD-YY reliably. A real-world export with inconsistent padding would
  break this — documented as a known limitation, not silently papered
  over.
* Currency text ("£12.50" / "GBP 12.50" / "12,50" / "12.5") is normalised
  with nested SUBSTITUTE + VALUE. A missing/unparseable price falls back
  to XLOOKUP against the product master's list price.
* Category and product name are pulled authoritatively from the product
  master via XLOOKUP on the (always-clean) product_id, rather than
  text-normalising the messy category column — preferred whenever a
  reliable key exists.
* Branch code, when blank, is backfilled via XLOOKUP on the
  TRIM/PROPER-normalised branch name text.
* XLOOKUP (not VLOOKUP) is used throughout: Anıl's Excel is a Microsoft
  365 subscription build (confirmed locally), which has had XLOOKUP since
  2019. VLOOKUP would only be the safer choice for a workbook that also
  needs to open in perpetual-license Excel 2019 or earlier — noted in the
  README as the trade-off being made.
"""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
OUTPUT_PATH = ROOT / "retail_sales_analysis.xlsx"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True)
ERROR_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
UNMATCHED_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")


def _read_csv(name: str) -> tuple[list[str], list[list[str]]]:
    with open(DATA_DIR / name, newline="") as f:
        reader = csv.reader(f)
        header = next(reader)
        rows = [row for row in reader]
    return header, rows


def _style_header(ws, ncols: int) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    ws.freeze_panes = "A2"


def _write_raw_data(wb: Workbook) -> int:
    header, rows = _read_csv("raw_orders.csv")
    ws = wb.create_sheet("Raw_Data")
    ws.append(header)
    for row in rows:
        # Numeric-looking cells (serial dates, quantity) get written as
        # numbers so Excel treats them as numbers, not text — matching
        # what a real system export would produce.
        typed_row = []
        for val in row:
            if val == "":
                typed_row.append(None)
            elif val.lstrip("-").isdigit():
                typed_row.append(int(val))
            else:
                typed_row.append(val)
        ws.append(typed_row)
    _style_header(ws, len(header))
    for col in range(1, len(header) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20
    return len(rows)


def _write_lookup(wb: Workbook, sheet_name: str, csv_name: str, table_name: str) -> None:
    header, rows = _read_csv(csv_name)
    ws = wb.create_sheet(sheet_name)
    ws.append(header)
    for row in rows:
        typed_row = [float(v) if _is_float(v) else v for v in row]
        ws.append(typed_row)
    _style_header(ws, len(header))
    for col in range(1, len(header) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 22

    n_rows = len(rows) + 1
    last_col = get_column_letter(len(header))
    table = Table(displayName=table_name, ref=f"A1:{last_col}{n_rows}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True, showFirstColumn=False
    )
    ws.add_table(table)


def _is_float(v: str) -> bool:
    try:
        float(v)
        return True
    except ValueError:
        return False


def _write_cleaned_data(wb: Workbook, n_raw_rows: int) -> None:
    ws = wb.create_sheet("Cleaned_Data")
    headers = [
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
    ws.append(headers)
    _style_header(ws, len(headers))

    for r in range(2, n_raw_rows + 2):
        # -- order_id / product_id: passthrough, already clean keys ----
        ws.cell(row=r, column=1, value=f"=Raw_Data!A{r}")
        ws.cell(row=r, column=4, value=f"=Raw_Data!D{r}")

        # -- order_date_clean: disambiguate DD/MM/YYYY vs MM-DD-YY vs --
        # -- serial vs spelled, relying on the generator's fixed zero- --
        # -- padded field widths (see module docstring).               --
        date_formula = (
            f'=IFERROR('
            f'IF(ISNUMBER(Raw_Data!B{r}),Raw_Data!B{r},'
            f'IF(ISNUMBER(SEARCH("/",Raw_Data!B{r})),'
            f'DATE(VALUE(RIGHT(Raw_Data!B{r},4)),VALUE(MID(Raw_Data!B{r},4,2)),VALUE(LEFT(Raw_Data!B{r},2))),'
            f'IF(ISNUMBER(SEARCH("-",Raw_Data!B{r})),'
            f'DATE(2000+VALUE(RIGHT(Raw_Data!B{r},2)),VALUE(LEFT(Raw_Data!B{r},2)),VALUE(MID(Raw_Data!B{r},4,2))),'
            f'DATEVALUE(Raw_Data!B{r})))),'
            f'"UNPARSEABLE")'
        )
        ws.cell(row=r, column=2, value=date_formula)

        # -- customer_name_clean: normalise case + collapse whitespace --
        ws.cell(row=r, column=3, value=f'=TRIM(PROPER(Raw_Data!C{r}))')

        # -- product_name / category: authoritative lookup on the ------
        # -- always-clean product_id, not text-normalisation.          --
        ws.cell(
            row=r, column=5,
            value=f'=IFERROR(XLOOKUP(D{r},tblProducts[product_id],tblProducts[product_name]),"UNMATCHED")',
        )
        ws.cell(
            row=r, column=6,
            value=f'=IFERROR(XLOOKUP(D{r},tblProducts[product_id],tblProducts[category]),"UNMATCHED")',
        )

        # -- branch_code_clean: keep if present, else backfill via a ---
        # -- normalised-text lookup on branch_name.                    --
        ws.cell(
            row=r, column=7,
            value=(
                f'=IF(Raw_Data!F{r}<>"",Raw_Data!F{r},'
                f'IFERROR(XLOOKUP(TRIM(PROPER(Raw_Data!G{r})),tblBranches[branch_name],tblBranches[branch_code]),"UNMATCHED"))'
            ),
        )
        ws.cell(
            row=r, column=8,
            value=f'=IFERROR(XLOOKUP(G{r},tblBranches[branch_code],tblBranches[branch_name]),"UNMATCHED")',
        )

        # -- quantity_clean: blanks stay flagged as MISSING, never ------
        # -- fabricated.                                                --
        ws.cell(row=r, column=9, value=f'=IF(Raw_Data!H{r}="","MISSING",Raw_Data!H{r})')

        # -- unit_price_clean: strip currency symbols/formats; a -------
        # -- missing/unparseable price backfills from the product ------
        # -- master's list price (a documented estimate, not the true --
        # -- transacted price).                                        --
        ws.cell(
            row=r, column=10,
            value=(
                f'=IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE('
                f'Raw_Data!I{r},"£",""),"GBP ",""),",",".")),'
                f'IFERROR(XLOOKUP(D{r},tblProducts[product_id],tblProducts[list_price]),"UNMATCHED"))'
            ),
        )

        # -- line_total: only computes when both inputs are genuinely --
        # -- numeric; otherwise reports N/A rather than a fabricated ---
        # -- number.                                                    --
        ws.cell(
            row=r, column=11,
            value=f'=IFERROR(IF(OR(ISTEXT(I{r}),ISTEXT(J{r})),"N/A",I{r}*J{r}),"N/A")',
        )

        # -- data_quality_flag: any negative/zero quantity or price, ---
        # -- or any UNMATCHED/MISSING/UNPARSEABLE cell in this row, ----
        # -- gets flagged for manual review.                            --
        ws.cell(
            row=r, column=12,
            value=(
                f'=IF(OR('
                f'AND(ISNUMBER(I{r}),I{r}<=0),'
                f'AND(ISNUMBER(J{r}),J{r}<=0),'
                f'I{r}="MISSING",J{r}="UNMATCHED",'
                f'E{r}="UNMATCHED",F{r}="UNMATCHED",G{r}="UNMATCHED",H{r}="UNMATCHED",'
                f'B{r}="UNPARSEABLE"'
                f'),"REVIEW","OK")'
            ),
        )

    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20

    last_row = n_raw_rows + 1
    # Conditional formatting: negative/zero quantity or price.
    ws.conditional_formatting.add(
        f"I2:J{last_row}",
        FormulaRule(formula=["AND(ISNUMBER(I2),I2<=0)"], fill=ERROR_FILL),
    )
    ws.conditional_formatting.add(
        f"J2:J{last_row}",
        FormulaRule(formula=["AND(ISNUMBER(J2),J2<=0)"], fill=ERROR_FILL),
    )
    # Conditional formatting: any lookup fell back to UNMATCHED/MISSING/UNPARSEABLE.
    for col_letter in ["B", "E", "F", "G", "H", "I", "J"]:
        ws.conditional_formatting.add(
            f"{col_letter}2:{col_letter}{last_row}",
            FormulaRule(
                formula=[f'OR({col_letter}2="UNMATCHED",{col_letter}2="MISSING",{col_letter}2="UNPARSEABLE")'],
                fill=UNMATCHED_FILL,
            ),
        )


def _write_new_order_entry(wb: Workbook) -> None:
    ws = wb.create_sheet("New_Order_Entry")
    headers = [
        "order_id", "order_date", "customer_name", "product_id",
        "category", "branch_code", "branch_name", "quantity", "unit_price",
    ]
    ws.append(headers)
    _style_header(ws, len(headers))
    ws.append(["Enter one new order per row below. The dropdowns on Category and Branch "
               "Name are the fix for two of Raw_Data's messiness patterns — they make it "
               "structurally impossible to type 'electronics ' or 'GLASGOW BUCHANAN' at "
               "entry time."] + [""] * (len(headers) - 1))
    ws.merge_cells(f"A2:{get_column_letter(len(headers))}2")
    ws["A2"].font = Font(italic=True, color="7F7F7F")

    categories = sorted({row[2] for row in _read_csv("products.csv")[1]})
    branch_names = [row[1] for row in _read_csv("branches.csv")[1]]

    dv_category = DataValidation(
        type="list", formula1=f'"{",".join(categories)}"', allow_blank=True
    )
    dv_category.error = "Pick a category from the list."
    dv_category.prompt = "Select a category"
    ws.add_data_validation(dv_category)
    dv_category.add("E3:E1000")

    dv_branch = DataValidation(
        type="list", formula1=f'"{",".join(branch_names)}"', allow_blank=True
    )
    dv_branch.error = "Pick a branch from the list."
    dv_branch.prompt = "Select a branch"
    ws.add_data_validation(dv_branch)
    dv_branch.add("G3:G1000")

    for col in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col)].width = 20


def _write_pivot_todo(wb: Workbook) -> None:
    ws = wb.create_sheet("PivotTable_TODO")
    ws["A1"] = "This sheet is intentionally empty — a real Excel PivotTable belongs here."
    ws["A1"].font = Font(bold=True, size=13)
    instructions = [
        "",
        "How to build it:",
        "1. Click any cell on the Cleaned_Data sheet.",
        "2. Insert -> PivotTable -> New Worksheet (or place it starting at A3 on this sheet).",
        "3. Rows: Branch_name_clean",
        "4. Columns: Category",
        "5. Values: Sum of line_total (set number format to currency, GBP)",
        "6. Add a Slicer on order_date_clean, grouped by Month, so the pivot is filterable "
        "by month — Insert -> Slicer (or Timeline) once the PivotTable exists.",
        "7. Optional: add a second PivotTable/chart of Sum of line_total by branch_name_clean "
        "only, as a simple bar chart, for a one-glance branch performance view.",
        "",
        "Note: line_total is text \"N/A\" on rows the formulas couldn't clean (see "
        "data_quality_flag = REVIEW) — the PivotTable will silently exclude those from the "
        "sum, which is correct behaviour here, but worth calling out in the README once this "
        "is built: state how many rows (and what % of total orders) were excluded this way.",
    ]
    for i, line in enumerate(instructions, start=2):
        ws.cell(row=i, column=1, value=line)
    ws.column_dimensions["A"].width = 100


def build() -> None:
    wb = Workbook()
    wb.remove(wb.active)  # drop the default empty sheet

    n_raw_rows = _write_raw_data(wb)
    _write_lookup(wb, "Lookup_Products", "products.csv", "tblProducts")
    _write_lookup(wb, "Lookup_Branches", "branches.csv", "tblBranches")
    _write_cleaned_data(wb, n_raw_rows)
    _write_new_order_entry(wb)
    _write_pivot_todo(wb)

    wb.save(OUTPUT_PATH)
    print(f"Wrote {OUTPUT_PATH} ({n_raw_rows} raw rows)")


if __name__ == "__main__":
    build()
