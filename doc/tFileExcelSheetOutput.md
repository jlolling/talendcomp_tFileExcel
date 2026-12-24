# tFileExcelSheetOutput

Writes the incoming flow row by row (or column by column) into a sheet of a workbook of the [tFileExcel suite](tFileExcel.md). It can create sheets as copies of a template sheet and reuse the styles, conditional formats, data validations and Excel tables of the template.

> **Applies to:** component version 16.0 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## Contents

1. [How it works](#how-it-works)
2. [Basic settings](#basic-settings)
3. [Advanced settings](#advanced-settings)
4. [Values, formats and formulas](#values-formats-and-formulas)
5. [Dynamic column](#dynamic-column)
6. [Reusing a template](#reusing-a-template)
7. [Return values](#return-values)
8. [Scenarios](#scenarios)
9. [Known limitations](#known-limitations)
10. [Troubleshooting](#troubleshooting)

## How it works

- The component writes every incoming record into the next row of the sheet, starting at *Row start index*, optionally after a header row. With *Exchange rows/columns* every record becomes a column instead.
- The sheet is created if it does not exist. With *Create sheet as copy* it is created as copy of another sheet (a template), including styles, conditional formats and data validations.
- The schema columns are written into consecutive sheet columns from *Column start*, or into individual columns (gaps possible).
- The workbook is changed in memory only. Save it with tFileExcelWorkbookSave.
- The incoming flow is passed through to the output flow unchanged.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Schema | `SCHEMA` | Schema | – | The columns to write. Date patterns and precisions of the columns are used as cell formats, see [Values, formats and formulas](#values-formats-and-formulas). |
| Sheet name or index (starts with 0) | `SHEET_NAME` | Java code (String or Integer) | `"sheet"` | Target sheet by name or index. A missing sheet is created: by name with this name, by an index beyond the last sheet as `"Sheet <index>"`. Characters not allowed in sheet names are replaced. |
| Create sheet as copy | `CREATE_SHEET_AS_COPY` | Check box | false | Creates the target sheet as copy of *Source Sheet*. The target sheet must not exist yet. Not possible in memory saving mode. |
| Source Sheet | `SOURCE_SHEET_NAME` | Java code (String or Integer) | `"template"` | Sheet to copy, by name or index. Only visible with *Create sheet as copy*. |
| Exchange rows/columns | `WRITE_IN_COLUMNS` | Check box | false | Writes every record as a column: the schema columns go down the rows, the next record goes into the next column. |
| Append to existing rows | `APPEND_ROWS` | Check box | false | Starts after the last row that is not empty, but not before *Row start index*. The styles are taken from the rows before (see [Reusing a template](#reusing-a-template)). Only visible without *Exchange rows/columns*. |
| Shift rows before writing | `SHIFT_ROWS` | Check box | false | Inserts each record as a new row: the existing rows below are moved down, and formulas referring to them are adjusted. Only visible without *Exchange rows/columns*. |
| Row start index (starts with 1) | `ROW_START_INDEX` | Java code (int) | `1` | Row of the first record, or of the header row with *Include header*. |
| Include header | `INCLUDE_HEADER` | Check box | false | Writes a header row first: the *Header name* of the column configuration or the schema column name. |
| Use individual column positions | `USE_COLUMN_POSITIONING` | Check box | false | Uses *Sheet column name* of the column configuration as position of each column. |
| Column start (starts with "A") | `COLUMN_START_INDEX` | Java code (String or int) | `"A"` | Sheet column of the first schema column, as letter or index (0-based). Only visible without *Use individual column positions*. |
| Column configuration | `COLUMN_CONFIG` | Table, one row per schema column, see below | – | Header names, positions, formats and options per column. |
| Remove rows below the last written row | `REMOVE_LAST_EMPTY_ROWS` | Check box | false | Deletes all rows below the last written row. Useful when an existing sheet with old data is filled again. Not possible in memory saving mode (a warning is logged). |
| Freeze Row (starts with row 1) | `FREEZE_ROW` | Java code (int) | – | Number of rows at the top that stay visible when scrolling, for example `1` for a header row. |
| Freeze Column (starts with "A" or 0) | `FREEZE_COL` | Java code (String or int) | – | First column that scrolls; all columns left of it stay visible. `"B"` keeps column A visible. If only a column is given, row 1 is frozen as well. |
| Group columns (e.g. "A-G,Z-AA") | `GROUP_COLS` | Java code (String) | – | Column ranges to group (outline), separated by `,`, each as `from-to` with letters. |
| Reuse existing style from the first written row(s) | `REUSE_STYLE` | Check box | false | Applies the cell styles of the first written data row to all following rows, see [Reusing a template](#reusing-a-template). The *Date or number format* of the column configuration is then not used. Only visible without *Exchange rows/columns*. |
| Reuse existing style alternating | `REUSE_STYLE_ALTERNATING` | Check box | false | Uses the styles of the first and the second data row alternately (for example for alternating background colours). Only visible with *Reuse existing style* (and without *Exchange rows/columns*). |
| Reuse styles for all columns | `REUSE_STYLES_FOR_ALL` | Check box | false | Also sets the styles of the cells of the row that are not written (up to the last used column). Creates these cells, which can make the file bigger. Only visible with *Reuse existing style* (and without *Exchange rows/columns*). |
| Reuse conditional formats from the first data row | `REUSE_CF` | Check box | false | Extends the conditional formats defined in the first data row to all written rows. Not possible in memory saving mode. Only visible without *Exchange rows/columns*. |
| Reuse the height from the first data row | `REUSE_FIRST_ROW_HEIGHT` | Check box | false | Applies the height of the first data row to all written rows. Only visible without *Exchange rows/columns*. |
| Extend cell range for written tables | `EXTEND_TABLE_CELL_RANGE` | Check box | false | Extends Excel tables (*Insert > Table*) in the written range to the last written row. Pivot tables based on such a table then use all data, see [Scenario 4](#scenario-4-update-a-pivot-table). Not possible in memory saving mode. Only visible without *Exchange rows/columns*. |
| Extend data validations for the written rows | `EXTEND_DATA_VALIDATIONS` | Check box | false | Copies the data validations (for example drop-down lists) of the first data row to all written rows. Not possible in memory saving mode. Only visible without *Exchange rows/columns*. |

Columns of *Column configuration*:

| Column (UI label) | Internal name | Input | Description |
|---|---|---|---|
| Header name | `HEADER` | Java code (String) | Text of the header row for this column. Empty: the schema column name. Only with *Include header*. |
| Sheet column name | `POSITION` | Java code (String or int) | Sheet column as letter (`"D"`) or index (`3`). Only with *Use individual column positions*. |
| Date or number format | `FORMAT` | Java code (String) | Excel format of the cells, for example `"dd.mm.yyyy"` or `"#,##0.00"`. Overrides the pattern of the schema column. Not used with *Reuse existing style*. |
| Auto size | `IS_AUTO_SIZE` | Check box | Sets the column width to fit the content after writing. |
| Comment | `IS_COMMENT` | Check box | Writes the value (String) as cell comment instead of the cell value, so another schema column can write the value into the same cell. |
| Hyperlink | `IS_HYPERLINK` | Check box | Writes the value (String) as hyperlink of the cell: `...://...` as URL, `mailto:...` as e-mail, everything else as file link. The cell keeps its value; an empty cell gets the link as text. |
| Group rows by | `GROUP_ROW` | Check box | Groups (outlines) consecutive rows with the same value in this column. See [Known limitations](#known-limitations). |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Overwrite existing cell content with null allowed | `WRITE_NULL` | Check box | false | On: a `null` value clears the cell. Off: the existing content of the cell is kept (useful to fill only some cells of a template). |
| Write zero date (e.g. 0000-00-00) as null | `WRITE_ZERO_DATE_AS_NULL` | Check box | **true** | Dates before year 1 are written as empty cells. |
| Forbid writing into locked cells (Only if the sheet is protected!) | `FORBID_WRITING_INTO_LOCKED_CELLS` | Check box | false | Stops with an error if a cell is locked and the sheet is protected, instead of writing into it. |

## Values, formats and formulas

| Java type | Cell |
|---|---|
| String | Text cell. A value starting with `=` is written as formula. |
| Integer, Long, Short, Float, Double, BigDecimal, BigInteger | Numeric cell |
| Date | Numeric cell with date format |
| Boolean | Boolean cell |
| other objects | Text cell with `toString()` |
| `null` | Cell unchanged, or cleared with *Overwrite existing cell content with null allowed* |

**Cell format** (without *Reuse existing style*), in this order:

1. *Date or number format* of the column configuration,
2. the date pattern of the schema column (Java patterns are converted: `yy` and `dd` become `YY` and `DD`),
3. for number columns with a precision: `#,##0` with this number of decimals, for example `#,##0.00`.

Use the English (internal) Excel format codes:

| Format | Example |
|---|---|
| `YYYY-MM-DD` | 2014-04-28 |
| `DD.MM.YYYY hh:mm:ss` | 28.04.2014 14:36:59 |
| `#,##0.00` | 1,234.23 |
| `####` | 1234 |

**Formulas:** `{row}` in a formula is replaced by the number of the current row. Function names must be English:

```
"=A{row}+D{row}"
"=SUM(E{row}:H{row})"
"=B{row}/2*100"
```

![Write formulas with {row}](testdata.png)

## Dynamic column

Since 16.0 the schema can contain one column of the type *Dynamic*, for example from a database input component with a Dynamic column. Its columns are written in place of the Dynamic column; the schema columns after it move to the right.

Schema `id`, `attributes` (Dynamic with the columns `color`, `weight`), `amount` gives the sheet columns:

| A | B | C | D |
|---|---|---|---|
| id | color | weight | amount |

- The number and the names of the Dynamic columns are taken from the first record. All following records must have the same number of Dynamic columns, otherwise the job stops with `The Dynamic column has ... columns but in the first record it had ... columns.` A Dynamic value `null` in a later record gives empty cells.
- *Include header*: the header row is written together with the first record. It contains the names of the Dynamic columns; the *Header name* of the column configuration applies to the other columns only. Without any record no header row is written.
- The column configuration of the Dynamic column (*Date or number format*, *Auto size*, *Group rows by*, *Comment*, *Hyperlink*) applies to all of its columns. The date pattern of the Dynamic column in the schema is not used as format, because it would also apply to number columns. The configuration of the other columns moves with them.
- The cell type follows the Java type of each value, see [Values, formats and formulas](#values-formats-and-formulas).
- *Exchange rows/columns* works the same way: the Dynamic columns become rows.

## Reusing a template

The most comfortable way to get nicely formatted files is a **template file**: a normal Excel file (not an Excel template) with header, column widths, styles, conditional formats and data validations, opened by tFileExcelWorkbookOpen.

- **Reuse existing style from the first written row(s):** the styles of the cells of the first written data row (not the header row) are memorized and applied to all following rows. With *Reuse existing style alternating* the first and second data row are used for odd and even rows.
- With *Append to existing rows* the styles are taken from the row(s) above the first written row.
- **Reuse conditional formats:** define one conditional format per column for the first data row; the component extends its range to all written rows.
- **Extend data validations:** define the validation for the first data row; it is copied to the written rows.
- **Create sheet as copy:** the template sheet is copied for each new sheet (for example per iteration), and can be deleted at the end with *Sheets to delete* of tFileExcelWorkbookSave.

## Return values

| Return value | Type | Availability | Description |
|---|---|---|---|
| `SHEET_NAME` | String | before | Name of the target sheet |
| `NB_LINE` | Integer | after | Number of written records (without header) |
| `LAST_ROW_INDEX` | Integer | after | Excel row number (1-based) of the last row that is not empty. Use `LAST_ROW_INDEX + 1` as *Row start index* to continue in a later subjob; this is more reliable than *Append to existing rows*. |
| `ERROR_MESSAGE` | String | after | Error message |

## Scenarios

### Scenario 1: A sheet per store from a template

![Create sheets as copy of a template](tFileExcelSheetOutput_basic5.png)

tFileExcelWorkbookOpen reads a template file. For every store (iteration) tFileExcelSheetOutput creates a new sheet as copy of sheet 0, named after the store, and fills it with header and data. Styles, alternating styles, conditional formats and row heights are taken from the template. tFileExcelWorkbookSave writes the result into a new file.

![Settings with header names, positions and formats](tFileExcelSheetOutput_basic2.png)

The second variant creates the sheets as copy of the sheet `"template"` and sets header names, positions and a *Date or number format* per column instead of reusing the template styles.

### Scenario 2: Reuse conditional formats and alternating styles

Template with conditional formats for the first data row:

![Template with conditional formats](excel_formatted_template.png)

![Rules of the conditional format](excel_formatted_template2.png)

Result with *Reuse existing style from the first written row(s)*, *Reuse existing style alternating* and *Reuse conditional formats from the first data row*:

![Result](excel_formatted_result.png)

![Another result with conditional formats](excel_formatted_result1.png)

The styles of the first two data rows are repeated alternately:

![Alternating styles](tFileExcelSheetOutput_reusing_formats_result.png)

### Scenario 3: Reuse data validations

The template defines a drop-down list (data validation) in the first data row of column V:

![Setup of the data validation](tFileExcelSheetOutput_data_validation_setup.png)

![The drop-down in Excel](tFileExcelSheetOutput_data_validation_popup.png)

Settings: *Reuse styles for all columns* and *Extend data validations for the written rows*:

![Component settings](tFileExcelSheetOutput_data_validation_comp_settings.png)

Every written row gets the drop-down:

![Result](tFileExcelSheetOutput_data_validation_result.png)

### Scenario 4: Update a pivot table

A pivot table cannot be created or changed by POI, but it can use an **Excel table** as data source, and the table can be extended.

1. Create an Excel file with an Excel table (*Insert > Table*) on a data sheet and fill it with some example rows.

   ![Excel table as data source](excel_pivot_template_use_table.png)

2. Create a pivot table based on this table, on another sheet.

   ![Configure the pivot table](excel_pivot_template_configure_pivot.png)

3. In the pivot table options switch on *Refresh data when opening the file*.

   ![Pivot table options](excel_pivot_template_options.png)

4. In the job: tFileExcelWorkbookOpen reads this template file. tFileExcelSheetOutput writes into the data sheet, starting at the first data row of the table (without header), with *Extend cell range for written tables*. Additionally the rows are grouped by `col2` (sheet column A), columns A to C are grouped (`"A-C"`) and row 1 is frozen.

   ![Job](tFileExcelSheetOutput_pivot.png)

5. tFileExcelWorkbookSave writes the result. When Excel opens it, the pivot table is refreshed with all rows.

   ![Data with grouping](excel_pivot_result_data.png)

   ![Refreshed pivot table](excel_pivot_result_pivot.png)

### Scenario 5: Write hyperlinks

![Hyperlink column](tFileExcelSheetInput_hyperlinks_excelfile_2.png)

`int_value` and `link` both go into column A: `int_value` writes the value, `link` (option *Hyperlink*) adds the hyperlink to the same cell. In the same way `comment` (option *Comment*) adds a comment to the cell of `bigdecimal_value` in column F. The column `string_value` gets the text format `"@"`.

### Scenario 6: Write formulas and read the results

![Write formulas and read them again](tFileExcelSheetOutIn_write_read_formula.png)

tRowGenerator delivers the values, tMap builds the formulas `"=A{row}*2"` and `"=CONCATENATE(B{row},A{row})"`, tFileExcelSheetOutput writes them. tFileExcelSheetInput reads the same sheet and gets the results:

![Written formulas and read results](tFileExcelSheetOutIn_write_read_formula_result.png)

## Known limitations

- *Group rows by*: the last row of each block of equal values stays outside the group (it is visible like a summary row when the group is collapsed). With several grouped columns with overlapping values the groups can differ from what you expect.
- Column ranges in *Group columns* must span at least three columns.
- The memory saving mode does not support: *Create sheet as copy*, *Remove rows below the last written row*, *Reuse conditional formats*, *Extend cell range for written tables*, *Extend data validations*, and writing into rows that were already flushed.
- Formulas must use English function names and `,` as separator.
- Only one Dynamic column per schema. It cannot be combined with *Use individual column positions* (the job stops with `Individual column positions cannot be used together with a Dynamic column in the schema.`).

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Create a copy of sheet: ... failed. This sheet does not exist` | *Source Sheet* wrong. |
| Copy fails because the name exists | The target sheet already exists. Use another name or delete it first. |
| `The cell: ... is locked and option forbid writing in protected cells is enabled.` | The cell is protected. Unlock it in the template or switch the option off. |
| Formula error when opening in Excel, or `FormulaParseException` | Use English function names, `,` as separator and `{row}` for the row. |
| Format of a column is ignored | *Reuse existing style* is on; then the template style wins. |
| Old data below the new rows | Use *Remove rows below the last written row*. |
| `... cannot work ... memory saving mode` | The function is not possible in memory saving mode. Switch it off in tFileExcelWorkbookOpen. |
| `The Dynamic column of the first record is null: its columns are unknown.` | The first record must carry the Dynamic value, its column names are taken from it. |
| `The Dynamic column has ... columns but in the first record it had ... columns.` | All records must have the same Dynamic columns. Write records with different columns into different sheets. |
