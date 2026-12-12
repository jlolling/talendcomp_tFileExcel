# tFileExcelNamedCellOutput

Writes values into named cells (Excel *names* that refer to one cell) of a workbook of the [tFileExcel suite](tFileExcel.md). Useful to fill a report template with single values like title, date or totals.

> **Applies to:** component version 13.10 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

The values can come from two sources, which can be combined:

1. **Incoming flow:** every record writes one cell. The record contains the name, the value and two options (see [Schema](#schema)).
2. **Cell output configuration:** a fixed list of names and value expressions, written **once at the end** of the component (after the flow).

The value is written like in [tFileExcelSheetOutput](tFileExcelSheetOutput.md#values-formats-and-formulas): a String starting with `=` becomes a formula. The cell style of the template is kept. The workbook is changed in memory only; save it with tFileExcelWorkbookSave.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema (fixed) | – | See [Schema](#schema). |
| Cell output configuration | `CELL_CONFIG` | Table, see below | – | Names and values written at the end of the component. |

Columns of *Cell output configuration*:

| Column (UI label) | Internal name | Input | Description |
|---|---|---|---|
| Cell name | `CELL_NAME` | Java code (String) | Name of the cell, for example `"report_title"`. |
| Value | `CELL_VALUE` | Java code (any type) | Value to write, for example `context.title` or `TalendDate.getCurrentDate()`. |
| Ignore missing cell | `IGNORE_MISSING_CELL` | Check box | A name that does not exist is ignored instead of stopping the job. |
| Don't write null | `DO_NOT_WRITE_NULL` | Check box | A `null` value is not written; the cell keeps its content. |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Forbid writing into locked cells (Only if the sheet is protected!) | `FORBID_WRITING_INTO_LOCKED_CELLS` | Check box | false | Stops with an error if a cell is locked and the sheet is protected. |

## Schema

The schema is fixed. The columns are used by their position:

| Column | Type | Description |
|---|---|---|
| `CELL_NAME` | String | Name of the cell |
| `CELL_VALUE` | Object | Value to write |
| `IGNORE_MISSING_CELL` | Boolean | `true`: a name that does not exist is ignored |
| `DO_NOT_WRITE_NULL` | Boolean | `true`: a `null` value is not written |

## Return values

| Return value | Type | Description |
|---|---|---|
| `NB_CELLS` | Integer | Number of written cells (from the flow and the configuration); missing names that were ignored are not counted |
| `ERROR_MESSAGE` | String | Error message |

## Scenarios

**Write a named cell from the configuration:**

![Simple job](tFileExcelNamedCellOutput.png)

**Fill a report template:** named cells for header values, together with tFileExcelSheetOutput for the detail rows.

![Report with named cells](tFileExcelNamedCellOutput_complex.png)

![Report over several sheets](tFileExcelNamedCellOutput_complex_multiple_sheets.png)

## Known limitations

- A `null` value without *Don't write null* leaves the cell unchanged anyway (null values are not written).
- Only names that refer to a single cell can be written.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Cell with name:... is missing!` | The name does not exist in the workbook (check the Name Manager) or refers to a range. Set *Ignore missing cell* if this is expected. |
| `The cell: ... is locked ...` | The cell is protected and *Forbid writing into locked cells* is on. |
