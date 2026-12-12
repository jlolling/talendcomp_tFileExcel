# tFileExcelReferencedCellInput

Reads single cells of a workbook of the [tFileExcel suite](tFileExcel.md). Every incoming record addresses one cell; the component adds the value, type, comment and colors of this cell to the record.

> **Applies to:** component version 13.10 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- The incoming flow must contain the columns `IN_CELL_REF`, `IN_SHEET_NAME_OR_INDEX`, `IN_CELL_ROW` and `IN_CELL_COL` (the schema of the component predefines them; use *Sync columns*).
- A cell is addressed either by `IN_CELL_REF` (Excel notation, optionally with sheet) or by `IN_SHEET_NAME_OR_INDEX` + `IN_CELL_ROW` + `IN_CELL_COL`.
- The output record contains all other columns of the incoming record that exist with the same name in the output schema, plus the `OUT_...` columns with the cell content.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema (predefined columns, own columns can be added) | – | See [Schema](#schema). |
| Ignore missing cells | `IGNORE_MISSING_CELLS` | Check box | false | A cell that does not exist or is empty delivers `null` values instead of stopping the job. |

## Schema

Input columns:

| Column | Type | Description |
|---|---|---|
| `IN_CELL_REF` | String | Cell reference like `"B6"` or `"Sheet1!A2"`. If set, row and column are taken from here; a sheet in the reference overrides `IN_SHEET_NAME_OR_INDEX`. |
| `IN_SHEET_NAME_OR_INDEX` | Object | Sheet name (String) or index (Integer, 0-based). Needed if the reference has no sheet. |
| `IN_CELL_ROW` | Integer | Row number (1-based), used if `IN_CELL_REF` is empty. |
| `IN_CELL_COL` | Object | Column as letter (String, `"B"`) or index (Integer, 0-based), used if `IN_CELL_REF` is empty. |

Output columns:

| Column | Type | Description |
|---|---|---|
| `OUT_CELL_VALUE_OBJECT` | Object | Value in its own type (String, Double, Date, Boolean) |
| `OUT_CELL_VALUE_STRING` | String | Value as Excel shows it; for formulas the result |
| `OUT_CELL_VALUE_DOUBLE` | Double | Value if the cell is a number |
| `OUT_CELL_VALUE_DATE` | Date | Value if the cell is a date |
| `OUT_CELL_VALUE_BOOLEAN` | Boolean | Value if the cell is a boolean |
| `OUT_CELL_FORMULA` | String | Formula of the cell (without leading `=`), `null` if the cell has no formula |
| `OUT_CELL_TYPE` | String | Type of the value: `String`, `Double`, `java.util.Date`, `Boolean`, `Byte` (error cell), `Object` (empty cell). Formula cells are `String`. |
| `OUT_CELL_COMMENT` | String | Text of the cell comment |
| `OUT_CELL_COMMENT_AUTHOR` | String | Author of the cell comment |
| `OUT_CELL_BG_COLOR` | String | Background color as `r:g:b` |
| `OUT_CELL_FG_COLOR` | String | Foreground (fill pattern) color as `r:g:b` |

Examples for the addressing:

![Examples of cell addresses](tFileExcelReferencedCellInput_input_examples.png)

## Return values

The `OUT_...` values of the current cell are also available as flow return values (`OUT_CELL_VALUE_OBJECT`, `OUT_CELL_VALUE_STRING`, `OUT_CELL_VALUE_DOUBLE`, `OUT_CELL_VALUE_DATE`, `OUT_CELL_VALUE_BOOLEAN`, `OUT_CELL_FORMULA`, `OUT_CELL_TYPE`, `OUT_CELL_COMMENT`, `OUT_CELL_COMMENT_AUTHOR`, `OUT_CELL_BG_COLOR`, `OUT_CELL_FG_COLOR`).

| Return value | Type | Description |
|---|---|---|
| `NB_LINE` | Integer | Number of cells read |
| `ERROR_MESSAGE` | String | Error message |

## Scenarios

**Read some cells:** tFixedFlowInput delivers the addresses, tFileExcelReferencedCellInput reads them.

![Job and settings](tFileExcelReferencedCellInput_example_job.png)

![Schema with input and output columns](tFileExcelReferencedCellInput.png)

**Read the same cell from all sheets:** see [tFileExcelSheetList](tFileExcelSheetList.md#scenarios).

## Known limitations

- An empty cell counts as missing: without *Ignore missing cells* it stops the job.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Cell does not exists: ref=...` | The cell is missing or empty. Check the address or set *Ignore missing cells*. |
| `No sheet name or index given!` | Neither the reference nor `IN_SHEET_NAME_OR_INDEX` names a sheet. |
| `Sheet with name:... does not exists.` | Sheet name wrong. |
| `Row index must >= 1` | `IN_CELL_ROW` is 0; rows start with 1. |
