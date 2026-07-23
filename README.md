# Retail Sales Excel Analysis — Multi-Branch Data Cleaning

[![Python](https://img.shields.io/badge/python-3.11-blue)](https://www.python.org/)
[![openpyxl](https://img.shields.io/badge/openpyxl-3.1-217346)](https://openpyxl.readthedocs.io/)
[![tests](https://img.shields.io/badge/tests-23%20passing-brightgreen)](tests/)

A genuinely messy synthetic UK multi-branch retail sales export, cleaned
entirely with real Excel formulas — XLOOKUP, conditional formatting, data
validation dropdowns, and a documented manual PivotTable step — plus three
VBA macros for the parts a formula can't do cleanly.

**Dataset:** synthetic but structurally realistic — 3,025 order rows across
6 UK branches and 15 products, generated with a fixed seed
(`src/generate_messy_data.py`). Every messiness pattern is deliberate and
documented, mirroring what a real multi-branch POS/ERP export with
inconsistent till systems and manual re-entry actually looks like:

- **Inconsistent date formats mixed in one column** — `DD/MM/YYYY` text,
  `MM-DD-YY` text, Excel serial numbers, and spelled-out dates
  ("3 Jan 2026"), all in `order_date_raw`.
- **Duplicate customers under 2-4 name variants** — typos, stray
  whitespace, inconsistent casing — the same person appearing as
  `"John Smith"`, `"JOHN SMITH"`, and `"  John Smith  "`.
- **~4% blanks each, independently**, in quantity, unit price, and branch
  code.
- **Mixed currency/number formats** in the raw price column — `"£12.50"`,
  `"12.5"`, `"12,50"`, `"GBP 12.50"`.
- **Exact duplicate rows** (25 re-entered orders, 10 of which keep the
  same `order_id` — a true duplicate submission; 15 get a fresh
  `order_id` — a re-scanned receipt) and **impossible values** (negative
  quantity, zero unit price).

**Stack:** Python 3.11 · openpyxl (formula/formatting/validation
generation) · Excel formulas (XLOOKUP, SUBSTITUTE, DATE/DATEVALUE) ·
VBA (3 macros)

---

## Why this project

1. **This is the only spreadsheet-native project in this set.** The
   sibling DA-track repos (SQL analytics, funnel/cohort,
   dashboard-in-Streamlit) all move data into Python or SQL before
   analysing it; this one keeps the cleaning logic inside the workbook
   itself — real Excel formulas doing the work, not Python precomputing
   values for display.
2. **The cleaning logic lives in the workbook, not in Python.** The
   `Cleaned_Data` sheet's 11 formula columns are real Excel formulas
   referencing `Raw_Data`/`Lookup_Products`/`Lookup_Branches` row by
   row — `build_workbook.py` assembles the workbook and writes those
   formula strings, but does not pre-compute a single cleaned value in
   Python. Excel evaluates every cell on open.
3. **Every fallback is visible, not silent.** A row that can't be
   resolved gets `"UNMATCHED"`, `"MISSING"`, or `"UNPARSEABLE"` in its
   own cell — never a fabricated number — and `data_quality_flag`
   surfaces any of those (or a non-positive quantity/price) as
   `"REVIEW"`, colour-highlighted via conditional formatting.
4. **VBA is used only where a formula genuinely isn't the better tool**
   (see `macros/README.md`) — spotting that boundary is itself part of
   demonstrating Excel fluency.

---

## Project Structure

```
retail-sales-excel-analysis/
├── src/
│   ├── generate_messy_data.py  # synthetic messy export, documented patterns, fixed seed
│   └── build_workbook.py       # assembles retail_sales_analysis.xlsx: formulas, formatting, validation
├── macros/
│   ├── HighlightDuplicateOrders.bas  # flags exact + re-entered duplicate orders
│   ├── ExportReviewRows.bas          # copies REVIEW-flagged rows to a triage sheet
│   ├── RefreshAndFormat.bas          # refreshes PivotCaches, autofits Cleaned_Data
│   └── README.md                     # why these are macros, not formulas, and how to import them
├── data/                        # generated CSVs (raw_orders, products, branches)
├── tests/                       # 23 tests: generator patterns/determinism, workbook structure
├── retail_sales_analysis.xlsx   # the workbook itself
└── pyproject.toml
```

---

## The workbook

| Sheet | Purpose |
|---|---|
| `Raw_Data` | The messy export, as-is — 3,025 rows, 9 columns, nothing cleaned. |
| `Lookup_Products` / `Lookup_Branches` | Clean master tables (`tblProducts`, `tblBranches`) every dirty row resolves against. |
| `Cleaned_Data` | 11 formula columns turning `Raw_Data` into usable rows, plus `data_quality_flag`. |
| `New_Order_Entry` | A data-entry sheet with `Category`/`Branch Name` dropdown validation — makes two of `Raw_Data`'s messiness patterns structurally impossible to re-introduce at entry time. |
| `PivotTable_TODO` | Intentionally empty — step-by-step instructions for the manual PivotTable (rows: branch, columns: category, values: sum of `line_total`, sliced by month). `openpyxl` can write formulas and formatting but not a real Excel PivotTable object, so this step is manual by necessity, not oversight. |

### Cleaning logic (`Cleaned_Data`), column by column

- **`order_date_clean`** — a nested `IF`/`ISNUMBER`/`SEARCH` chain
  disambiguates serial numbers, `DD/MM/YYYY`, `MM-DD-YY`, and spelled-out
  dates, relying on the generator's fixed zero-padded field widths.
  **Known limitation:** a real-world export with inconsistent padding
  would break the fixed-position `LEFT`/`MID`/`RIGHT` parse — documented
  here rather than silently assumed away.
- **`customer_name_clean`** — `TRIM(PROPER(...))` collapses whitespace
  and casing variants to one canonical spelling.
- **`product_name` / `category`** — pulled authoritatively via `XLOOKUP`
  on the always-clean `product_id`, rather than text-normalising the
  messy category column — preferred whenever a reliable key exists.
- **`branch_code_clean`** — kept if present, otherwise backfilled via
  `XLOOKUP` on the `TRIM`/`PROPER`-normalised branch name.
- **`unit_price_clean`** — nested `SUBSTITUTE` strips `£`/`GBP `/comma
  decimals; a still-unparseable price falls back to the product master's
  list price via `XLOOKUP` — a documented estimate, not the true
  transacted price.
- **`line_total`** — only computes when both quantity and price are
  genuinely numeric; otherwise reports `"N/A"` rather than a fabricated
  number. (A PivotTable summing `line_total` will silently exclude these
  — correct behaviour, but worth stating alongside the finished pivot how
  many rows and what % of orders that excludes.)
- **`data_quality_flag`** — `"REVIEW"` if quantity/price is non-positive
  or any of the above fell back to a sentinel value; `"OK"` otherwise.
  Conditional formatting highlights both the sentinel cells and the
  non-positive quantity/price cells directly.

### XLOOKUP, not VLOOKUP

Anıl's Excel is a Microsoft 365 subscription build (confirmed locally),
which has had `XLOOKUP` since 2019 — used throughout for cleaner syntax
and left-to-right lookups without a helper column. `VLOOKUP` would only
be the safer choice for a workbook that also needs to open in a
perpetual-license Excel 2019 or earlier; noted here as the trade-off
being made, not an oversight.

---

## Why three of these are VBA macros, not formulas

`macros/README.md` has the full reasoning per macro. Short version:
`HighlightDuplicateOrders` needs a multi-column composite key that's more
maintainable as a `Dictionary`-based VBA loop than a `COUNTIFS` formula
dragged down 3,000+ rows; `ExportReviewRows` and `RefreshAndFormat` are
one-click actions someone re-running this workbook would want, not
per-row logic a formula belongs in. `.bas` files are kept as
version-controlled plain text since `openpyxl` cannot write a runnable
VBA project into `.xlsx` — see `macros/README.md` for the import steps.

---

## Quickstart

```bash
# 1. install
pip install -e ".[dev]"

# 2. regenerate the messy data (fixed seed — deterministic)
python3 src/generate_messy_data.py

# 3. rebuild the workbook from data/
python3 src/build_workbook.py

# 4. run the tests
pytest tests/ -v
```

---

## Technical Notes

- **Formulas are strings, not computed values.** `openpyxl` writes and
  reads formula *text*; it has no calculation engine. The 23 tests in
  `tests/` check the generator's statistical properties (determinism,
  injected-pattern rates) and the workbook's structure (sheets, headers,
  table/validation/conditional-formatting registration, formula tokens)
  — not the numeric results Excel would compute on open. Opening the
  file in Excel (or LibreOffice Calc) is required to see actual
  evaluated output.
- **`Cleaned_Data` does not deduplicate.** The formula pipeline cleans
  each row independently; the 25 injected duplicate rows (10 same-ID, 15
  re-entered under a fresh ID) pass through untouched. That's the
  documented gap `HighlightDuplicateOrders.bas` exists to close.
- **Synthetic but honest:** every messiness pattern and its approximate
  rate is documented in `generate_messy_data.py`'s module docstring —
  nothing in the cleaned output is a surprise the generator doesn't
  already admit to creating.
