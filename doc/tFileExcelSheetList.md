# tFileExcelSheetList

Lists the sheets of a workbook of the [tFileExcel suite](tFileExcel.md), optionally filtered by regular expressions. Typically used to read all (or some) sheets with tFileExcelSheetInput in an iteration.

> **Applies to:** component version 14.1 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- For every sheet that passes the filter the component delivers one row in the output flow, or one iteration via *Iterate*.
- The values of the current sheet are also available as flow return values (`SHEET_NAME`, `SHEET_INDEX`, ...), for example for a tFileExcelSheetInput after *Iterate*.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema (fixed) | – | See [Output schema](#output-schema). |
| All Sheets | `ALL_SHEETS` | Check box | **true** | Lists all sheets. Off: only the sheets that match *Sheet filters*; without filter entries all sheets are listed. |
| Sheet filters (regex) | `SHEET_FILTERS` | Table: *Filter* Java code (String, regular expression) | – | A sheet is listed if its name matches **one** of the expressions completely (for example `"Sheet[0-9]{1,2}"`). Matching is case-sensitive. Only visible without *All Sheets*. |

## Output schema

| Column | Type | Description |
|---|---|---|
| `COUNT_SHEETS` | Integer | Number of all sheets in the workbook (not only the listed ones) |
| `SHEET_INDEX` | Integer | Index of the sheet, starting with 0 |
| `SHEET_NAME` | String | Name of the sheet |
| `SHEET_ROW_COUNT` | Integer | Index of the last row of the sheet as POI reports it (0-based), which is the number of rows minus 1 for a sheet that starts in row 1 |

## Return values

| Return value | Type | Availability | Description |
|---|---|---|---|
| `SHEET_NAME` | String | flow | Name of the current sheet |
| `SHEET_INDEX` | Integer | flow | Index of the current sheet (0-based) |
| `SHEET_ROW_COUNT` | Integer | flow | As the schema column |
| `COUNT_SHEETS` | Integer | flow | Number of all sheets |
| `NB_LINE` | Integer | after | Number of listed sheets |
| `ERROR_MESSAGE` | String | after | Error message |

## Scenarios

**Read all sheets by name:** tFileExcelSheetList iterates over the sheets, tFileExcelSheetInput uses `(String) globalMap.get("tFileExcelSheetList_1_SHEET_NAME")` as *Sheet name or index*.

![Iterate over the sheets by name](list_sheets_and_input.png)

**Read all sheets by index:** the same with `(Integer) globalMap.get("tFileExcelSheetList_1_SHEET_INDEX")`. Reading by index avoids problems with special characters in sheet names.

![Iterate over the sheets by index](list_sheets_and_input_by_index.png)

**Only some sheets:** filter `"Sheet[0-9]{1,2}"` and write the rows of all matching sheets into one file.

![Sheet filter](tFileExcelSheetList_job_properties.png)

**Read the same cell from all sheets:** tFileExcelReferencedCellInput reads cell B2 of every listed sheet, with the sheet index from the iteration.

![Read the same cell of all sheets](tFileExcelSheetList_read_same_values.png)

## Known limitations

- *SHEET_ROW_COUNT* is not a count of rows but the index of the last row, and empty rows in between are included. In memory saving mode rows already flushed to disk are counted as well, see [Memory saving mode](tFileExcel.md#memory-saving-mode).
- Hidden and very hidden sheets are listed like visible ones.
- Matching of the filters is case-sensitive and must cover the whole name; use `"(?i).*sales.*"` for a case-insensitive part match.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Workbook is not initialized!` | *Workbook* names a tFileExcelWorkbookOpen that has not run before this component. |
| `PatternSyntaxException` | A *Sheet filter* is no valid regular expression. |
| No sheet is listed | No filter matches the complete sheet name. Check upper and lower case, spaces, or use `.*` around the part. |
| A tFileExcelSheetInput after *Iterate* always reads the same sheet | It uses a fixed sheet name. Use `globalMap.get("tFileExcelSheetList_1_SHEET_NAME")` or `..._SHEET_INDEX` as *Sheet name or index*. |
