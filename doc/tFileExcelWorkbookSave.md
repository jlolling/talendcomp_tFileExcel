# tFileExcelWorkbookSave

Writes a workbook of the [tFileExcel suite](tFileExcel.md) into a file, optionally encrypted.

> **Applies to:** component version 13.10 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- Deletes the sheets given in *Sheets to delete* (typically template sheets), optionally evaluates all formulas, and writes the workbook into the file.
- Afterwards the workbook is **closed and removed from `globalMap`**. It cannot be used by other components later in the job. Place this component with *OnSubjobOk* after all components that read or write the workbook.
- The file must have the type of the workbook: XLS stays XLS, XLSX stays XLSX.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Workbook | `WORKBOOK` | Component list | – | The tFileExcelWorkbookOpen that holds the workbook. |
| Filename | `FILENAME` | Java code (String, file path) | `"/path/to/excel_output_file"` | Target file. If the extension is missing or does not fit the workbook type, `.xls` or `.xlsx` is appended. If the workbook was read from a file of another type, the save fails. An existing file is overwritten. |
| Create directories if not exists | `CREATE_DIRS` | Check box | **true** | Creates the missing parent directories. With this option the file name must contain a directory. (Missing directories are created in any case when the file is written, see [Known limitations](#known-limitations).) |
| Sheets to delete | `TEMPLATE_SHEETS` | Table: *Sheet name or index* Java code (String or int) | – | Sheets removed before saving, by name (`"template"`) or index (`0`). A name that does not exist stops the job. Not possible in memory saving mode. |
| Evaluate all formulas | `EVALUATE_ALL_FORMULAS` | Check box | false | Calculates all formulas and stores the results in the file. Useful if the file is read by programs that only use the cached results. Skipped (with a warning) in memory saving mode. |
| Encrypt file (reads the output file again and encrypts it, only supported for XLSX files) | `ENCRYPT_FILE` | Check box | false | Writes the file encrypted (agile encryption) so that Excel asks for the password. Only for XLSX. |
| Password | `PASSWORD` | Java code (String) | `"secret"` | Password for the encryption. If the field is empty, the file is written without encryption. Only visible with *Encrypt file*. |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Optimize Workbook Styles (can reduce file size for xls) | `OPTIMZE_HSSF_WB_STYLES` | Check box | false | Removes unused and duplicate cell styles before saving. Only for XLS workbooks, which have a limit of about 4000 styles; without effect for XLSX. |
| Optimize Workbook Fonts (can reduce file size for xls) | `OPTIMZE_HSSF_WB_FONTS` | Check box | false | Removes unused and duplicate fonts before saving. Only for XLS workbooks; without effect for XLSX. |

## Return values

| Return value | Type | Description |
|---|---|---|
| `COUNT_SHEETS` | Integer | Number of sheets written (after deleting) |
| `FILENAME` | String | Absolute path of the written file, including an appended extension |
| `ERROR_MESSAGE` | String | Error message if saving failed |

## Scenarios

**Save and delete the template sheet:**

![Save a workbook and delete template sheets](tFileExcelWorkbookSave_basic.png)

The workbook was filled from a template file. The sheet `"template"` and the sheet with index 1 are removed before saving, and all formulas are evaluated.

**Save encrypted:**

![Save encrypted](tFileExcelWorkbookSave_basic_encrypted.png)

## Known limitations

- Missing directories are created when the file is written, also with *Create directories if not exists* switched off.
- Encryption is only supported for XLSX.
- After saving, the workbook cannot be used again in the same job; open the file again with a new tFileExcelWorkbookOpen if needed.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Workbook cannot be saved into a type different from input type` | The input was `.xls` and the output `.xlsx` (or the other way around). Use the same type. |
| `delete sheet: ... failed: sheet does not exists` | A name in *Sheets to delete* does not exist (any more). |
| `Deleting a sheet cannot work ... memory saving mode` | Sheets cannot be deleted in memory saving mode. |
| `Output file: ... has not an absolute path!` | *Create directories if not exists* with a file name without directory. |
| Later components fail with a missing workbook | The workbook was already saved and closed. Move tFileExcelWorkbookSave to the end of the job. |
