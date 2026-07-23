# Macros

`openpyxl` can write formulas, conditional formatting, and data validation into
`.xlsx`, but it cannot write a runnable VBA project — that requires the
`.xlsm` binary format and a compiled `vbaProject.bin`, which isn't something
a Python build script can produce safely. So these three macros are kept as
plain-text `.bas` modules here, version-controlled like any other source
file, to be imported by hand into a macro-enabled copy of the workbook.

**To use:** open `retail_sales_analysis.xlsx`, "Save As" `.xlsm`, then in the
VBA editor (Alt+F11 / Option+F11) go to File → Import File and pick each
`.bas` below.

## `HighlightDuplicateOrders.bas`

Flags exact-duplicate rows on `Raw_Data` (same `order_id`, or same
customer/product/branch/date combination re-entered under a new
`order_id` — the two duplicate patterns the generator injects, see the
root README's Technical Notes). Deliberately a macro rather than a
formula: catching "same order_id twice" is a one-line `COUNTIF`, but
catching "same order re-entered under a fresh order_id" needs a
multi-column key that's more readable as a VBA loop with a `Dictionary`
than as a nested `COUNTIFS` formula dragged down 3,000+ rows.

## `ExportReviewRows.bas`

Copies every `Cleaned_Data` row where `data_quality_flag = "REVIEW"` into
a fresh `Review_Queue` sheet, for someone to work through by hand. Reruns
cleanly — clears and rebuilds `Review_Queue` each time rather than
appending, so it's safe to run after every re-pull of `Raw_Data`.

## `RefreshAndFormat.bas`

Refreshes every PivotTable and PivotCache in the workbook and autofits
`Cleaned_Data`'s columns. Meant to be run after editing `New_Order_Entry`
or re-running `build_workbook.py`, before reading the PivotTable on
`PivotTable_TODO`.
