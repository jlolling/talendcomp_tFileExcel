# tFileExcelSheetInputUnpivot

Unpivots (normalizes) the rows read by a [tFileExcelSheetInput](tFileExcelSheetInput.md): each value of a column range becomes an own record together with its column header. Part of the [tFileExcel suite](tFileExcel.md).

> **Applies to:** component version 15.1 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- The component is connected to the output flow of a tFileExcelSheetInput and gets the current Excel row from it (setting *tFileExcelSheetInput component*).
- At the first row it reads the header cells of the pivot column range from the *Row index of the header*. If the row does not exist or the range contains no header, the job stops with an error (since 15.0; before, the component delivered silently no records).
- For every incoming row it delivers one record per header cell: the header value, the cell value of this column in the current row, and the original row and column of the value.
- All columns of the incoming flow that exist with the same name in the output schema are copied into every record. This way the tFileExcelSheetInput provides the row headers (for example ID and product).

Example: 3 rows with 4 price categories give 12 records.

| Input (Excel) | | | | | |
|---|---|---|---|---|---|
| **ID** | **Product** | **Cat1** | **Cat2** | **Cat3** | **Cat4** |
| 1 | Steel | 1000 | 1100 | 1300 | 1400 |
| 2 | Plastic | 2000 | 2100 | 2300 | 2400 |

| Output | | | | | |
|---|---|---|---|---|---|
| **id** | **product** | **category** | **price** | **original_row** | **original_column** |
| 1 | Steel | Cat1 | 1000.0 | 3 | 2 |
| 1 | Steel | Cat2 | 1100.0 | 3 | 3 |
| ... | | | | | |

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| tFileExcelSheetInput component | `SHEET_INPUT_COMP` | Component list | – | The tFileExcelSheetInput that reads the rows. It must be the component whose flow comes into this component. |
| Schema | `SCHEMA` | Schema | – | Output columns: the columns copied from the input flow, plus the four columns selected below. |
| Row index of the header | `HEADER_ROW_INDEX` | Java code (int) | `1` | Row (1-based) that contains the headers of the pivot columns. |
| Start column index of the pivot data | `UNPIVOT_COLUMN_START_INDEX` | Java code (String or int) | `"A"` | First column of the pivot range, as letter (`"C"`) or index (`2`). With `"A"` or `0` the range starts at the first header cell that is not empty. |
| End column index of the pivot data | `UNPIVOT_COLUMN_STOP_INDEX` | Java code (String or int) | – | Last column of the pivot range (inclusive), as letter or index. Empty: the range ends before the first empty header cell. |
| Column for the normalized header | `HEADER_COLUMN` | Column list | – | Output column for the header value. Its type decides the conversion (String, numbers, Date with the column pattern, Boolean). |
| Column for the normalized value | `VALUE_COLUMN` | Column list | – | Output column for the cell value. Its type decides the conversion. If it is not nullable, an empty cell is an error. |
| Ignore errors while getting values | `IGNORE_VALUE_ERROR` | Check box | false | A value that cannot be converted is set to `null` instead of stopping the job. The message is put into `ERROR_MESSAGE`. |
| Original row index of the value | `VALUE_ROW_INDEX_COLUMN` | Column list | – | Integer output column for the Excel row number (1-based) of the value. |
| Original column index of the value | `VALUE_COL_INDEX_COLUMN` | Column list | – | Integer output column for the column index (0-based) of the value. |

## Return values

| Return value | Type | Availability | Description |
|---|---|---|---|
| `INDEX_FIRST_NORMALIZED_COLUMN` | Integer | flow | Index (0-based) of the first column of the pivot range |
| `NB_LINE_NORMALIZED_COLUMNS` | Integer | flow | Number of columns in the pivot range |
| `NB_LINE_INPUT` | Integer | after | Number of incoming rows |
| `NB_LINE_OUTPUT` | Integer | after | Number of delivered records |
| `ERROR_MESSAGE` | String | after | Last error message |

## Scenario: Unpivot prices by product and price category

The sheet contains products in rows and price categories in columns C to F:

![Excel input](tFileExcelSheetInputUnpivot_excel_input.png)

tFileExcelSheetInput reads ID and product (columns A and B) from row 3:

![Input component](tFileExcelSheetInputUnpivot_input_component.png)

tFileExcelSheetInputUnpivot uses row 2 as header and starts the pivot range at column C. The header goes into `category`, the value into `price`:

![Settings of the unpivot component](tFileExcelSheetInputUnpivot_comp_settings.png)

Result:

![Normalized output](tFileExcelSheetInputUnpivot_output.png)

Note: in this screenshot the two index columns are swapped in the settings (*Original row index of the value* points to `original_column` and the other way around). Therefore `original_row` shows the column index (2 to 5 for C to F) and `original_column` the row number (3 to 5). With the columns selected correctly, the first record is `1 | Steel | Cat1 | 1000.0 | 3 | 2`.

## Known limitations

- The header cells are read once, at the first incoming row. Changing the sheet (for example in an iteration) needs a new component run.
- Only one header row is supported.
- *Ignore errors while getting values* applies to the values only. A header that cannot be converted to the type of the header column always stops the job.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `The reference to the component tFileExcelSheetInput cannot be null` | *tFileExcelSheetInput component* names a component that has not run before this one, or not the one whose flow comes in. Select the tFileExcelSheetInput connected to this component. |
| `Failed to get normalized header as ... row: ... column: ...` | A header cell cannot be converted to the type of *Column for the normalized header*. Use type String, or a Date pattern that fits the cells. |
| `Fail to get value from original row: ... col: ... Error: ...` | A value cannot be converted to the type of *Column for the normalized value*. Change the type, or switch on *Ignore errors while getting values* to get `null`. |
| `Value schema column: ... is configured as not nullable but value is null` | An empty cell in the pivot range. Make the value column nullable. |
| `No header found in row ... of sheet ... starting at column ...: the row does not exist.` / `...: the header cells are empty.` | *Row index of the header* points to the wrong row (it is 1-based), the header row is empty, or the column range contains no header. Correct the row index or the start and end column. Up to version 14.1 the component delivered no records instead (`NB_LINE_NORMALIZED_COLUMNS` was 0). |
| `Cell index must be >= 0` (version 14.0 and older) | The header row is empty or does not exist and no *End column index* is set. Fixed in 14.1; with older versions set the end column or correct *Row index of the header*. |
| Wrong values in the index columns | *Original row index* and *Original column index* point to the swapped schema columns. Both must be Integer. |
