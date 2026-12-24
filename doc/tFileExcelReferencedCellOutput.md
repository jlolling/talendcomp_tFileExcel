# tFileExcelReferencedCellOutput

Writes single cells of a workbook of the [tFileExcel suite](tFileExcel.md). Every incoming record addresses one cell and contains its value and optionally a comment.

> **Applies to:** component version 15.1 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- The incoming flow must contain the predefined columns (see [Schema](#schema)); use *Sync columns*.
- A cell is addressed either by `CELL_REF` (Excel notation, optionally with sheet) or by `SHEET_NAME_OR_INDEX` + `CELL_ROW` + `CELL_COL`.
- A sheet given by name is created if it does not exist; a sheet given by index must exist.
- The value is written like in [tFileExcelSheetOutput](tFileExcelSheetOutput.md#values-formats-and-formulas): a String starting with `=` becomes a formula (`{row}` is replaced by the row of the cell), `null` leaves the cell unchanged.
- The workbook is changed in memory only. Save it with tFileExcelWorkbookSave.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema (predefined columns, own columns can be added) | – | See [Schema](#schema). |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Forbid writing into locked cells (Only if the sheet is protected!) | `FORBID_WRITING_INTO_LOCKED_CELLS` | Check box | false | Stops with an error if a cell is locked and the sheet is protected. |
| Do not set cell style. Helpful in case of writing into cells with predefined cell styles. | `DO_NOT_SET_CELL_STYLE` | Check box | false | Keeps the existing style (format, colors) of the cells. Without it, the component may give text cells a text format. |

## Schema

| Column | Type | Description |
|---|---|---|
| `CELL_REF` | String | Cell reference like `"B6"` or `"Sheet1!A2"`. If set, row and column are taken from here. |
| `SHEET_NAME_OR_INDEX` | Object | Sheet name (String) or index (Integer, 0-based). Used if the reference has no sheet. |
| `CELL_ROW` | Integer | Row number (1-based), used if `CELL_REF` is empty. |
| `CELL_COL` | Object | Column as letter (String) or index (Integer, 0-based), used if `CELL_REF` is empty. |
| `CELL_VALUE_OBJECT` | Object | Value to write (String, number, Date, Boolean) |
| `CELL_COMMENT` | String | Comment to set at the cell (optional) |
| `CELL_COMMENT_AUTHOR` | String | Author of the comment (optional) |

## Return values

| Return value | Type | Description |
|---|---|---|
| `NB_LINE` | Integer | Number of written cells |
| `ERROR_MESSAGE` | String | Error message |

## Scenarios

**Write some cells:**

![Job and schema](tFileExcelReferencedCellOutput.png)

![Values in a tFixedFlowInput](tFileExcelReferencedCellOutput_example.png)

tFixedFlowInput delivers addresses, values and comments; tFileExcelReferencedCellOutput writes them; tFileExcelWorkbookSave saves the file.

**Keep the cell styles of a template:** with *Do not set cell style* the colors and formats of the template stay as they are:

![Template cells keep their style](tFileExcelSheetOutput_prevent_changing_cell_style.png)

## Known limitations

- Sheets can only be created by name, not by index.
- In memory saving mode only cells in rows still in memory can be written; template rows and rows already flushed to disk cannot be changed, see [Memory saving mode](tFileExcel.md#memory-saving-mode).
- A formula is not evaluated when it is written. Use *Evaluate all formulas* in tFileExcelWorkbookSave if programs read the cached result.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `row index cannot be null or lower 0` / `column index cannot be null` | Neither `CELL_REF` nor row and column are given. |
| `Sheet is not initialized!` | No sheet is given in the reference or in `SHEET_NAME_OR_INDEX`. |
| `Sheet with index: ... does not exists` | Sheets can only be created by name. |
| `The cell: ... is locked ...` | The cell is protected and *Forbid writing into locked cells* is on. |
