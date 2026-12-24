# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

Talend component suite tFileExcel* for reading and writing Excel workbooks (Apache POI).
User-facing behaviour and parameters are described in the Markdown manuals in `doc/` (overview `doc/tFileExcel.md`, one file per component, linked from `README.md`). Update them when a parameter or behaviour changes; the "Applies to" line names the version.

## Build

```bash
mvn clean install                      # test, assemble component(s), copy them to ${custom_component_folder}
mvn test -Dtest=SomeTest#someMethod   # single test class or method
```

Java 17 (`release` in the compiler plugin); `cimt-talendcomp-maven-plugin` 5.0: the components are assembled in the phase `install`, `mvn package` only builds the jar. `custom_component_folder` is defined in `~/.m2/settings.xml`.
Test input files live in `src/test/resources` (with sub folders). Tests get them with `TestUtil.getTestFile("sub/file.xlsx")`, which copies them to `/tmp/talendcomp_tFileExcel_test/`, and write output via `TestUtil.getOutputFile(...)` into the same folder. Never reference absolute local paths in tests. `TestExcelSheetInput` is `@Ignore`d (its file is not public). Template tests use the test dependency `io.github.jlolling:mock-talend-javajet`: `TestTemplates` compiles all javajet files and generates every phase with the defaults from `_java.xml` (a template reading an undeclared parameter fails); `TestSheetOutputGenerated` generates a job (WorkbookOpen, SheetOutput, WorkbookSave) from the real templates, compiles and runs it. Use this pattern for new template tests. `TestExcelComp` and `org.apache.poi.ss.examples.ConditionalFormats` are no JUnit tests and still use old local paths.

## Structure

- `src/main/java` (`de.jlo.talendcomp.excel`): the runtime library. Generated job code calls these classes by fully qualified name.
- `src/main/components/<Name>/`: `<Name>_java.xml` (descriptor), `*.javajet` (code-generation templates), `<Name>_messages.properties` (labels, `LONG_NAME` required) and the icon. A parameter change usually touches all three plus the library.
- Memory saving mode (POI `SXSSFWorkbook`): POI before 6.0 does not see the rows of the template in a streaming sheet (`getLastRowNum()` is -1, `getRow()` is null) and forgets flushed rows in `getLastRowNum()`. Use `SpreadsheetFile.getSheetLastRowNum(sheet)` and `SpreadsheetFile.getSheetRow(sheet, index)` instead of `sheet.getLastRowNum()`/`sheet.getRow()`. The former patched POI build is not used any more.
- Dynamic schema type (since 16.0, tFileExcelSheetOutput; tFileExcelSheetInput planned): `routines/system/Dynamic*.java` are copies of the Talend classes, only to compile and test against; `maven-jar-plugin` excludes `routines/**` from the jar because the job brings its own. `DynamicColumnLayout` maps schema columns to data (sheet) columns and back (the Dynamic column at schema index k stands for n columns, known at run time); `SpreadsheetFile.setDynamicColumn` declares it, so SpreadsheetInput can reuse it. The begin template detects the column by `id_Dynamic`, calls `setDynamicColumn` and defers the header (`setDynamicSchemaHeader`); `SpreadsheetOutput` expands the record and moves the schema-index-keyed column configuration at the first record. Not combinable with individual column positions. Tests: `TestDynamicColumnLayout`, `TestSheetOutputDynamic`, `TestSheetOutputDynamicGenerated`.
- Message properties exist in English, German (`_de`) and French (`_fr`); change labels in all of them.
- Components: tFileExcelWorkbookOpen, tFileExcelWorkbookSave, tFileExcelSheetInput, tFileExcelSheetInputUnpivot, tFileExcelSheetOutput, tFileExcelSheetList, tFileExcelReferencedCellInput, tFileExcelReferencedCellOutput, tFileExcelNamedCellInput, tFileExcelNamedCellOutput. Each has its own plugin `<execution>` in `pom.xml`.
  Only tFileExcelWorkbookOpen bundles the jars; the others set `noJars` and need a jar-bundling component in the same job.
- Generated at `install`, do not hand-edit: the `<IMPORTS>` block and HEADER `VERSION`/`RELEASE_DATE` in `_java.xml`, and jars in the component folders. Bump the version in `pom.xml`.
