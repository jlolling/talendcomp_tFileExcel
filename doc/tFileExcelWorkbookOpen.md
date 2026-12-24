# tFileExcelWorkbookOpen

Opens an Excel file or a byte array, or creates an empty workbook, and keeps it in memory for the other components of the [tFileExcel suite](tFileExcel.md).

> **Applies to:** component version 16.0 (`pom.xml`), code state December 2026.
> The column *Input* of the tables is explained in [Parameter input kinds](tFileExcel.md#parameter-input-kinds).

## How it works

- The component reads the file completely into memory (or creates a new workbook) and puts it into `globalMap` under `workbook_<component name>`. All other components of the suite select it in their setting *Workbook*.
- The workbook type (XLS or XLSX) is taken from the file extension, from the first bytes of a byte array, or from the setting *Spreadsheet type* for a new workbook. tFileExcelWorkbookSave can only save into the same type.
- The input file is never changed. Writing is done by tFileExcelWorkbookSave, into the same or another file.
- This component contains the libraries for the whole suite and must be part of every job that uses the suite.
- It is a start component and can also be used in iterations, for example to process many files.

## Basic settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Create empty workbook | `CREATE_EMPTY_WORKBOOK` | Check box | false | Creates a new, empty workbook instead of reading a file. |
| Use file from byte array | `USE_BYTEARRAY` | Check box | false | Reads the workbook from a byte array instead of a file. Only visible without *Create empty workbook*. |
| Filename | `FILENAME` | Java code (String, file path) | `"/path/to/excel_input_file"` | File to read. The extension decides the type: `.xls` or `.xlsx`/`.xlsm`. The name must have at least 5 characters; an empty file (0 bytes) is an error. Only visible without *Create empty workbook* and without *Use file from byte array*. |
| Name of variable, that holds the byte array | `BYTEARRAY` | Java code (byte[]) | `yourByteArrayVariable` | Expression that delivers the content of the file, for example `(byte[]) globalMap.get("excel_content")`. The type is detected from the first bytes. Only visible with *Use file from byte array*. |
| Spreadsheet type | `SPREADSHEET_TYPE` | Closed list: `XLS`, `XLSX` | XLS | Type of the new workbook. Only visible with *Create empty workbook*. |
| Memory saving mode (only for XLSX format, data can only be appended!) | `CREATE_STREAMING_WORKBOOK` | Check box | false | Uses the POI streaming workbook for XLSX. Saves memory when writing many rows, but has many restrictions, see [Memory saving mode](tFileExcel.md#memory-saving-mode). Without effect for XLS. |
| Die if file not exists (otherwise create empty workbook) | `DIE_IF_FILE_NOT_EXISTS` | Check box | **true** | On: a missing or unreadable file stops the job. Off: an empty workbook of the type given by the file extension is created instead. For a byte array: on means an empty array stops the job. Only visible without *Create empty workbook*. |
| File needs a password to open | `DECRYPT_FILE` | Check box | false | The file is encrypted. Only visible without *Create empty workbook* and without *Memory saving mode*. |
| Password | `PASSWORD` | Java code (String) | `"secret"` | Password to decrypt the file. Works for XLS and XLSX. Only visible with *File needs a password to open*. |

## Advanced settings

| Setting (UI label) | Internal name | Input | Default | Description |
|---|---|---|---|---|
| Add Functions | `FUNCTION_ADDONS` | Table: *Name* Java code (String), *Class Name* Java code (String) | – | Registers own formula functions, used when formulas are evaluated. *Name* is the English function name as used in formulas, *Class Name* the fully qualified name of a class that implements POI's `org.apache.poi.ss.formula.functions.Function` or `FreeRefFunction`. The class must be on the classpath of the job (for example via `tLibraryLoad`). Registration is global for the JVM. |
| Zip-bomb warning threshold | `ZIP_BOMB_WARNING_THRESHOLD` | Java code (number) | `0.005d` | Minimum compression ratio POI accepts for the parts of an XLSX file (POI default 0.01). Files with highly compressed content (for example many empty cells) are rejected as possible "zip bomb" otherwise. Only values up to 0.01 are applied; empty keeps the POI default. In memory saving mode the check is switched off. |

## Return values

| Return value | Type | Description |
|---|---|---|
| `COUNT_SHEETS` | Integer | Number of sheets in the workbook |
| `ERROR_MESSAGE` | String | Error message if opening failed |

## Scenario: Open an encrypted file and read it

![Open an encrypted file](tFileExcelWorkbookOpen_basic_open_file.png)

tFileExcelWorkbookOpen opens a password protected XLS file; tFileExcelSheetInput reads its first sheet.

## Known limitations

- A password protected file cannot be opened in memory saving mode.
- Binary `.xlsb` files cannot be opened.

## Troubleshooting

| Symptom | Cause and solution |
|---|---|
| `Unknown or missing type of the file` | The file name has no `.xls`, `.xlsx` or `.xlsm` extension. |
| `Excel file: ... does not exists or canot be read!` | Path wrong or not readable. Switch off *Die if file not exists* to create an empty workbook instead. |
| `... is empty (has length of zero bytes)!` | The file exists but is empty; it is not a workbook. |
| `Zip bomb detected!` | The file is highly compressed. Lower *Zip-bomb warning threshold*, for example `0.001d`. |
| `Tried to allocate an array of length ..., but the maximum length for this record type is 100,000,000` (version 14.0 and older) | A part of the XLSX file (usually a sheet with about a million rows) is larger than 100 MB unpacked, POI refuses it. Fixed in 14.1: the limit is lifted while the workbook is opened. The workbook still has to fit into the Java heap, also in memory saving mode. |
| `... given password does not match!` | Wrong password for an XLSX file. |
| `NoClassDefFoundError` of POI classes in other components | tFileExcelWorkbookOpen is missing in the job, it brings the libraries. |
