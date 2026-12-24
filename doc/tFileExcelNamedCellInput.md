# tFileExcelNamedCellInput

Lists all named cells (Excel *names* that refer to one cell) of a workbook of the [tFileExcel suite](tFileExcel.md) with their values.

> **Applies to:** component version 16.0 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- The component delivers one record per name defined in the workbook (*Formulas > Name Manager* in Excel).
- Only names that refer to a **single cell** deliver a value; names of ranges, of formulas over other sheets and of cells in sheets that do not exist deliver `null` for value and reference and `-1` for row and column.
- Names without a sheet reference, for example a constant (`=0.19`) or a name whose cells were deleted (`#REF!`), stop the job, see [Troubleshooting](#troubleshooting).
- The values are also available as flow return values, for example after *Iterate*.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema (fixed) | – | See [Output schema](#output-schema). |

## Output schema

| Column | Type | Description |
|---|---|---|
| `CELL_NAME` | String | Name |
| `CELL_VALUE` | Object | Value: String, Double, Date or Boolean. Formulas deliver their result as String. Empty and error cells deliver `null`. |
| `CELL_CLASS_NAME` | String | Java class of the value, for example `java.lang.Double`; `null` for empty cells |
| `CELL_REF` | String | Cell reference as in the name definition, for example `$F$8` |
| `CELL_ROW` | Integer | Row number (1-based) |
| `CELL_COL` | Integer | Column index (0-based) |
| `CELL_INDEX` | Integer | Number of the name in the workbook (0-based) |
| `SHEET_NAME` | String | Sheet of the cell |

## Return values

| Return value | Type | Availability | Description |
|---|---|---|---|
| `CELL_NAME`, `CELL_VALUE`, `CELL_CLASS_NAME`, `CELL_REF`, `CELL_ROW`, `CELL_COL`, `CELL_INDEX`, `SHEET_NAME` | as schema | flow | Values of the current name |
| `NB_CELLS` | Integer | after | Number of names |
| `ERROR_MESSAGE` | String | after | Error message |

## Scenario

![Job and schema](tFileExcelNamedCellInput.png)

![Job design](tFileExcelNamedCellInput_simple_job.png)

Result:

![Output](tFileExcelNamedCellInput_demo_jobdesign.png)

## Known limitations

- Names that refer to ranges deliver no value.
- Names that refer to a constant or are broken (`#REF!`) stop the job; there is no option to skip them.
- Formula cells deliver their formatted result as String, not as number or date.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Invalid cell reference:0.19` (or another value) | A name in the workbook refers to a constant or formula without a sheet. Remove the name in Excel (*Formulas > Name Manager*) or change it to refer to a cell. |
| `Invalid cell reference:#REF!` | A name refers to deleted cells. Remove or correct it in the *Name Manager*. |
| Value and reference `null`, row and column `-1` | The name refers to a range or to a sheet that does not exist. Only single cells deliver values. |
| `NB_CELLS` is higher than the number of names shown in Excel | Hidden names (for example print areas `_xlnm.Print_Area` or names of filters) are counted and delivered as well. Filter them by `CELL_NAME`. |
