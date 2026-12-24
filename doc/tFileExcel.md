# tFileExcel component suite

Talend components to read and write Excel workbooks (XLS and XLSX) with Apache POI: sheets row by row, single cells, named cells, formulas, comments, hyperlinks, styles, conditional formats, data validations and Excel tables.

> **Applies to:** component version 15.1 (`pom.xml`), code state December 2026.

## Contents

1. [Components](#components)
2. [How the components work together](#how-the-components-work-together)
3. [Installation](#installation)
4. [Common conventions](#common-conventions)
5. [Parameter input kinds](#parameter-input-kinds)
6. [Memory saving mode](#memory-saving-mode)
7. [Formulas](#formulas)
8. [Known limitations](#known-limitations)

## Components

| Component | Purpose | Manual |
|---|---|---|
| tFileExcelWorkbookOpen | Opens an Excel file (or a byte array) or creates an empty workbook. **Always needed.** | [tFileExcelWorkbookOpen.md](tFileExcelWorkbookOpen.md) |
| tFileExcelWorkbookSave | Writes the workbook into a file, optionally encrypted. Only needed if something was changed. | [tFileExcelWorkbookSave.md](tFileExcelWorkbookSave.md) |
| tFileExcelSheetList | Lists the sheets of the workbook, optionally filtered by regular expressions. | [tFileExcelSheetList.md](tFileExcelSheetList.md) |
| tFileExcelSheetInput | Reads a sheet row by row. Columns by position, with gaps, or found by the header line. | [tFileExcelSheetInput.md](tFileExcelSheetInput.md) |
| tFileExcelSheetInputUnpivot | Unpivots (normalizes) the rows read by a tFileExcelSheetInput. | [tFileExcelSheetInputUnpivot.md](tFileExcelSheetInputUnpivot.md) |
| tFileExcelSheetOutput | Writes rows (or columns) into a sheet, creates sheets as copies of templates, reuses styles, conditional formats, data validations and tables. | [tFileExcelSheetOutput.md](tFileExcelSheetOutput.md) |
| tFileExcelReferencedCellInput | Reads single cells addressed by an incoming flow. | [tFileExcelReferencedCellInput.md](tFileExcelReferencedCellInput.md) |
| tFileExcelReferencedCellOutput | Writes single cells addressed by an incoming flow. | [tFileExcelReferencedCellOutput.md](tFileExcelReferencedCellOutput.md) |
| tFileExcelNamedCellInput | Lists all named cells with their values. | [tFileExcelNamedCellInput.md](tFileExcelNamedCellInput.md) |
| tFileExcelNamedCellOutput | Writes values into named cells. | [tFileExcelNamedCellOutput.md](tFileExcelNamedCellOutput.md) |

All components are in the palette under **File/Spreadsheet**.

![The icons of the suite](tFileExcelCompSuite.png)

## How the components work together

1. **tFileExcelWorkbookOpen** opens or creates the workbook and keeps it in memory (in `globalMap` under `workbook_<component name>`).
2. The sheet and cell components select this workbook in their setting *Workbook* and read or change it. Several of them can work with the same workbook, one after the other, also in iterations.
3. **tFileExcelWorkbookSave** writes the workbook into a file. After saving, the workbook is closed and removed from `globalMap`; it cannot be used later in the job. Connect it with *OnSubjobOk* after all writing components.

A workbook that is only read does not need tFileExcelWorkbookSave.

![Typical job: open a template, write a sheet per store, save](tFileExcelOverview.png)

## Installation

- Since version 14.0 the components are built for **Java 17** and use **Apache POI** (since 15.1 version 5.5.1, before 5.2.3). They need a Studio and job runtime with Java 17, for example Talend 8 or [Talaxie](https://talaxie.github.io/).
- Download the release from <https://github.com/jlolling/talendcomp_tFileExcel/releases> (or build with `mvn install`) and copy all component folders into the user component folder of your Studio. How to set it up is described on the [help page for custom components](https://jan-lolling.de/).
- **Only tFileExcelWorkbookOpen contains the libraries** (POI and its dependencies). The other components use them through it, so every job needs a tFileExcelWorkbookOpen.
- These components usually do not work together with the built-in Talend Excel components in the same job, because those bring older POI libraries. Use either the built-in components or this suite in a job.

## Common conventions

| Item | Convention |
|---|---|
| Sheet | Name (`"Sheet1"`) or index starting with 0 (`0`). A name is a String expression, an index a number. |
| Row | Row numbers start with **1**, as shown in Excel. |
| Column | Column letter (`"A"`, `"AB"`) or index starting with **0** (`0` is column A). |
| Cell reference | Excel notation, optionally with sheet: `"B6"`, `"Sheet1!A2"`. |
| Sheet names | Characters not allowed by Excel (`/ \ ? * [ ]`) are removed or replaced by a space, and long names are cut to 30 characters. |
| File types | `.xls` (BIFF8, HSSF) and `.xlsx`, `.xlsm` (OOXML, XSSF). The type is taken from the file extension. |

## Parameter input kinds

Each manual lists the settings with the UI label, the internal name, the kind of input, the default and a description. The column *Input* names the kind of field:

| Input | Meaning |
|---|---|
| **Java code** (type) | Text field. The content is put into the generated job code as a Java expression of the given type: text in double quotes (`"Sheet1"`), numbers without (`0`). Context variables, `globalMap` values and method calls are possible (`(String) globalMap.get("tFileExcelSheetList_1_SHEET_NAME")`). Optional fields can stay empty. |
| **Component list** | Selection of another component of the job, for example the tFileExcelWorkbookOpen. |
| **Closed list** | Selection of one of the predefined values. |
| **Column list** | Selection of a column of the component's schema. |
| **Table** | List of entries, each with its own columns. The kind of each column is given. |
| **Check box** | On or off. |
| **Schema** | Columns of the flow. Fixed (read-only) or defined by you. |

Check boxes, lists and schemas are fixed when the job code is generated and cannot be set by a context variable. Some fields are only visible under the conditions given in their description.

## Memory saving mode

tFileExcelWorkbookOpen can open XLSX workbooks in the *memory saving mode* (POI streaming workbook, SXSSF). Only a window of rows is kept in memory, so very large sheets can be written. In this mode:

- Rows can only be **appended**. *Append to existing rows* of tFileExcelSheetOutput continues after the last row of the template sheet.
- The rows of the template file and the rows still in memory can be read (for example by tFileExcelSheetInput, or for reusing styles). Rows written by the job that were already flushed to disk cannot be read or changed any more, and rows of the template cannot be overwritten.
- Not possible: creating a sheet as copy, deleting sheets, reusing conditional formats, extending tables and data validations, removing rows, evaluating formulas before saving, reading a password protected file.
- An existing file is still loaded completely first; the mode saves memory only for the rows written by the job.

## Formulas

- **Writing:** a String value that starts with `=` is written as formula (tFileExcelSheetOutput, tFileExcelReferencedCellOutput, tFileExcelNamedCellOutput). Use the English function names and `,` as argument separator, for example `"=SUM(E{row}:H{row})"`. In tFileExcelSheetOutput `{row}` is replaced by the number of the current row.
- **Reading:** formula cells are evaluated and their result is returned. If the evaluation fails (for example because the formula references another file), the value cached in the file is used.
- **Custom functions:** functions POI does not know can be added in tFileExcelWorkbookOpen (*Add Functions*).
- tFileExcelWorkbookSave can evaluate all formulas before saving, so that programs which read only the cached values see current results.

## Known limitations

- The libraries are only in tFileExcelWorkbookOpen; a job without it cannot use the other components.
- Binary `.xlsb` files are accepted by their extension, but POI cannot open them as workbook.
- The memory saving mode has the restrictions listed above.
- Further limitations are described in the manual of each component.
