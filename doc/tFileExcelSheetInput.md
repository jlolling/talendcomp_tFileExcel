# tFileExcelSheetInput

Reads a sheet of a workbook of the [tFileExcel suite](tFileExcel.md) row by row. The columns can be read consecutively, at individual positions with gaps, or found by their name in a header line.

> **Applies to:** component version 15.0 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## Contents

1. [How it works](#how-it-works)
2. [Basic settings](#basic-settings)
3. [Advanced settings](#advanced-settings)
4. [Column positions](#column-positions)
5. [Data types](#data-types)
6. [Empty rows and cells](#empty-rows-and-cells)
7. [Return values](#return-values)
8. [Scenarios](#scenarios)
9. [Known limitations](#known-limitations)
10. [Troubleshooting](#troubleshooting)

## How it works

- The component reads the rows of one sheet from *Row start index* to the last row of the sheet and delivers one record per row.
- Each schema column is read from one sheet column. Which one is decided by the [column positions](#column-positions).
- The cell value is converted into the type of the schema column: numbers, dates, booleans and text are converted in both directions where possible (see [Data types](#data-types)). Formula cells deliver their result.
- The component needs a tFileExcelWorkbookOpen. It can read many sheets in an iteration, for example after a tFileExcelSheetList.
- A tFileExcelSheetInputUnpivot can be connected to unpivot the rows.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Close workbook (Only if this is the last read operation and no write takes place) | `CLOSE_WORKBOOK` | Check box | false | Closes the workbook after reading and frees its resources. Only if no other component uses the workbook afterwards. |
| Schema | `SCHEMA` | Schema | – | The columns to read. See [Data types](#data-types). The *Nullable* flag matters: an empty cell in a not nullable column is an error. |
| Sheet name or index (starts with 0) | `SHEET_NAME` | Java code (String or Integer) | `0` | Sheet to read: a name (`"Data"`) or an index (`0` is the first sheet). The sheet must exist. |
| Find sheet tolerant | `FIND_SHEET_TOLERANT` | Check box | false | Finds the sheet by name ignoring case, spaces, `_` and `-`. Only for names, not for indexes. |
| Row start index (starts with 1) | `ROW_START_INDEX` | Java code (int) | `1` | First row to read. With a header line, set it to the first row after the header. |
| Limit rows to | `ROW_STOP_INDEX` | Java code (int) | – | Maximum number of records to deliver. Rows skipped by *Skip empty rows* are not counted. Empty or `0`: no limit. |
| Stop at empty row | `STOP_AT_EMPTY_ROW` | Check box | false | Stops at the first row in which all columns of the schema are empty. See [Empty rows and cells](#empty-rows-and-cells). |
| Skip empty rows | `SKIP_EMPTY_ROW` | Check box | false | Skips rows in which all columns of the schema are empty. Only visible without *Stop at empty row*. |
| Use individual column configuration | `USE_COLUMN_POSITIONING` | Check box | false | Off: the schema columns are read consecutively from *Column start*. On: the positions are set in *Column configuration*. |
| Use Header to config positions of columns | `CONFIG_COLUMN_BY_HEADER` | Check box | false | The position of each column is found by its name in the header line. Only visible with *Use individual column configuration*. |
| Find column position in header by regex | `CONFIG_HEADER_BY_REGEX` | Check box | false | *Name in Header* is a regular expression. Only visible with *Use Header to config positions of columns*. |
| Header line | `HEADER_ROW_INDEX` | Java code (int) | `1` | Row of the header line (1-based). Only visible with *Use Header to config positions of columns*. |
| Column start (starts with "A") | `COLUMN_START_INDEX` | Java code (String or int) | `"A"` | Sheet column of the first schema column, as letter (`"C"`) or index (`2`). Only visible without *Use individual column configuration*. |
| Column configuration | `COLUMN_CONFIG` | Table, one row per schema column, see below | – | Only visible with *Use individual column configuration*. |

Columns of *Column configuration*:

| Column (UI label) | Internal name | Input | Description |
|---|---|---|---|
| Sheet column name | `POSITION` | Java code (String or int) | Sheet column as letter (`"D"`) or index (`3`). Not used with *Use Header to config positions of columns*. A column without position is read from the sheet column with the index of the schema column. |
| Name in Header | `HEADER_NAME` | Java code (String) | Name of the column in the header line, compared ignoring case and surrounding spaces. Empty: the name of the schema column. With *Find column position in header by regex* a regular expression that must match the whole header text (ignoring case), for example `"Customer\\s.*"`. |
| Ignore if missing | `IGNORE_MISSING` | Check box | Only with header configuration: if the header is not found, the column stays `null` instead of stopping the job. |
| Read cell comment | `READ_COMMENT` | Check box | Delivers the text of the cell comment instead of the cell value. Only for String columns. |
| Use last value for empty | `KEEP_LAST` | Check box | An empty cell gets the last value read in this column. Useful for merged cells or grouped lists. |
| Ignore Errors | `IGNORE_ERROR` | Check box | A conversion error is logged as warning and the value stays `null`, instead of stopping the job. |
| Read cell style as CSS String | `READ_CELL_STYLE` | Check box | Delivers the cell style (font, colors, borders, alignment) as CSS text instead of the value. Only for String columns. |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Language/Country for number format | `NUMBERFORMAT_LOCALE` | Java code (String) | `"en"` | Locale to parse numbers stored as text (for example `"de"` reads `1.234,5`), and for text dates. Format `"de"` or `"de_DE"`. Empty: English without grouping. |
| Use grouping for thousand | `USE_GROUPING` | Check box | **true** | The number format of the locale uses thousands separators. Only used if a locale is set. |
| Use for String->Double conversion the Schema precision if set and use the locale and grouping settings above | `OVERRIDE_EXCEL_NUMBER_FORMAT` | Check box | false | For schema columns with a precision: numeric cells read into String columns are formatted with at most this number of decimals, using the locale and grouping above, instead of the Excel display format. |
| Default date format | `DEFAULT_DATE_FORMAT` | Java code (String) | – | Date pattern (Java `SimpleDateFormat`) for the case that a formula cannot be evaluated and its cached date result is read into a String column. |
| Parse date/time from visible text | `PARSE_DATE_FROM_VISIBLE_STRING` | Check box | false | For Date columns: parses the text shown in Excel (with the pattern of the schema column) instead of using the numeric date value. Useful if cells are formatted as date but contain other values. |
| Parse Date lenient | `PARSE_DATE_LENIENT` | Check box | **true** | Text dates are parsed leniently (for example `32.01.2024` becomes `01.02.2024`). Off: invalid dates are errors. |
| Return zero dates (e.g. 0000-00-00) as null | `RETURN_ZERO_DATE_AS_NULL` | Check box | **true** | Dates before year 1 (Excel value 0) are delivered as `null`. |
| Return Hyperlink URL | `RETURN_LINK` | Check box | false | For text cells with a hyperlink: delivers the link address instead of the visible text. |
| Concatenate Label\|URL | `ADD_LINK_TO_LABEL` | Check box | false | Delivers `label|address`. Only visible with *Return Hyperlink URL*. |
| Trim columns | `TRIMSELECT` | Table: *Trim* Check box, one row per schema column | – | Removes leading and trailing spaces, tabs and line breaks from the text of the column. |

## Column positions

| Mode | Settings | Example |
|---|---|---|
| Consecutive | *Use individual column configuration* off, *Column start* `"B"` | Schema columns 1, 2, 3 are read from B, C, D. |
| Individual positions | *Use individual column configuration* on, *Sheet column name* per column | `"A"`, `"D"`, `"K"`: gaps are possible, the order can differ from the sheet. |
| By header | additionally *Use Header to config positions of columns* | The column with the header `Customer` is read into the schema column `customer`, wherever it is. |

With header configuration a header that is not found stops the job (unless *Ignore if missing* is set for the column). The header row itself is not skipped automatically: set *Row start index* to the row after the header.

## Data types

| Schema type | Cell types and conversion |
|---|---|
| String | Text as it is. Numbers and dates as Excel shows them (display format of the cell). Booleans as `true`/`false`. Formula: the result. |
| Integer, Long, Short, Float, Double, BigDecimal | Numbers directly. Text is parsed with the number locale. |
| Date | Date cells directly. Text is parsed with the date pattern of the schema column and, if it does not fit, with common patterns (`yyyy-MM-dd`, `dd.MM.yyyy`, `MM/dd/yyyy`, ...). |
| Date with comment `duration` | If the *Comment* of the schema column is `duration`, the cell is read as duration (time span) and delivered as Date counted from 1970-01-01. |
| Boolean | Booleans directly. Text and numbers: `true`, `1`, `yes` and similar are true. |
| Other types | Read as String. |

If a formula cannot be evaluated (for example it references an external file), the value stored in the file at the last calculation is used.

## Empty rows and cells

- A row is empty if all cells of the **schema columns** are empty (with *Read cell comment*: if the comments are empty). Other cells of the row do not matter.
- Rows that do not exist in the file at all are delivered as records with only `null` values, unless *Stop at empty row* is on: then the reading stops there.
- An empty cell becomes `null`. If the schema column is not nullable, this is an error (`Cell in column ... has no value!`), unless *Ignore Errors* is set.

## Return values

| Return value | Type | Availability | Description |
|---|---|---|---|
| `SHEET_NAME` | String | before | Name of the sheet |
| `CURRENT_ROW_INDEX` | Integer | flow | Excel row number (1-based) of the current record |
| `NB_LINE` | Integer | after | Number of delivered records (without skipped empty rows and without the empty row at which the reading stopped) |
| `LAST_ROW_INDEX` | Integer | after | Number of the last row of the sheet (1-based), independent of how many rows were read |
| `MAX_ROW_INDEX` | Integer | after | Index of the last row of the sheet (0-based), i.e. `LAST_ROW_INDEX - 1` |
| `ERROR_MESSAGE` | String | after | Error message |

## Scenarios

### Scenario 1: Read columns by their letters

![Columns by letter](tFileExcelSheetInput_job_properties.png)

Reading starts in row 2 and stops at the first empty row. *Use individual column configuration* with *Sheet column name* `"A"`, `"B"`, `"D"`, `"E"`: column C is left out. Conversion errors in column `value` are ignored, and `result` delivers the cell comment instead of the value.

### Scenario 2: Find the columns by the header line

![Columns by header](tFileExcelSheetInput_basic.png)

The header is in row 1, the data start in row 2. With *Use Header to config positions of columns* and *Find column position in header by regex* each column is found by a regular expression, for example `id` by `"Customer\\s[A-z]*"` and `date` by `"Create\\sdate"`.

### Scenario 3: Read all sheets

See [tFileExcelSheetList](tFileExcelSheetList.md#scenarios).

### Scenario 4: Read hyperlinks

The sheet contains a hyperlink in column A:

![Excel file with a hyperlink](tFileExcelSheetInput_hyperlinks_excelfile.png)

In the advanced settings *Return Hyperlink URL* and *Concatenate Label|URL* are on:

![Settings for hyperlinks](tFileExcelSheetInput_hyperlinks.png)

A `tExtractRegexFields` splits label and URL with the expression `"^([\\-A-Za-z0-9/=?&:\\.\\\\]*)\\|([\\-A-Za-z0-9/?=&:\\.]*)"`:

![Split label and URL](tFileExcelSheetInput_hyperlinks_regex.png)

Result:

```
|link                         |link_label|link_url            |fname|lname  |number |date      |
|Heise.de|http://www.heise.de/|Heise.de  |http://www.heise.de/|Jan  |Lolling|123.345|10-05-1965|
```

If only the URL is needed, switch off *Concatenate Label|URL* and leave out the regex component.

### Scenario 5: Read cell styles

![Read the cell style](tFileExcelSheetInput_read_cellstyle_job.png)

Column A is read twice: once as value and once with *Read cell style as CSS String*. The style is delivered like:

```
border-bottom-style:none;border-top-style:none;border-left-style:none;border-right-style:none;font-family:Calibri;font-size:12px;color:#000000;
```

### Scenario 6: Read the results of formulas

A sheet is written with formulas by tFileExcelSheetOutput and read again by tFileExcelSheetInput in the same job; the input delivers the calculated values.

![Write and read formulas](tFileExcelSheetInput_Output_read_formula_values.png)

## Known limitations

- *Default date format* is only used for the cached result of a formula that cannot be evaluated, not for normal date cells read into String columns (those use the Excel display format).
- *Read cell comment* and *Read cell style as CSS String* only work for String columns.
- *Name in Header* is converted to lower case before it is used, also as regular expression. Upper case escapes therefore change their meaning (`\S`, `\D`, `\W` become `\s`, `\d`, `\w`); use character classes like `[^ ]` instead.
- In memory saving mode the rows of the template file can be read, but not the rows written by the job that were already flushed to disk.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Sheet with name:... does not exists!` | Name wrong. Use *Find sheet tolerant* or the index. |
| `Column with name: ... does not exists in header!` | Header text differs, or *Header line* is wrong. Check the header, use a regex, or set *Ignore if missing*. |
| `Cell in column N has no value!` | Empty cell in a not nullable schema column. Make the column nullable or set *Ignore Errors*. |
| `Read column X in row number=N failed: Unparseable number` | Number stored as text in another format. Set *Language/Country for number format* (for example `"de"`). |
| Wrong dates from text | Set the date pattern in the schema column. |
| The header line appears as first record | Set *Row start index* to the row after the header. |
| Many empty records at the end | The sheet contains formatted but empty rows. Use *Stop at empty row* or *Skip empty rows*. |
