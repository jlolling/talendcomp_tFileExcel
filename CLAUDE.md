# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

Talend component suite tFileExcel* for reading and writing Excel workbooks (Apache POI).
User-facing behaviour and parameters are described in the Markdown manuals in `doc/` (overview `doc/tFileExcel.md`, one file per component, linked from `README.md`). Update them when a parameter or behaviour changes; the "Applies to" line names the version.

## Build

```bash
mvn clean install                      # test, assemble component(s), copy them to ${custom_component_folder}
mvn test -Dtest=SomeTest#someMethod   # single test class or method
```

Java 11; `cimt-talendcomp-maven-plugin` 5.0: the components are assembled in the phase `install`, `mvn package` only builds the jar. `custom_component_folder` is defined in `~/.m2/settings.xml`.
These tests read or write fixed local paths (`/var/testdata/excel`, `/Data/Talend/testdata`, `/home/jan-lolling/...`) and fail elsewhere: `TestExcelSheetInput`, `TestExcelSheetOutput`, `TestNamedCellOut`, `TestReferencedCellOutput`, `TestSpreadsheetFile`. Only `TestGenericDateUtil` and `TestExcelSheetInputUnpivot` run anywhere. Use `-DskipTests` when the files are unavailable.

## Structure

- `src/main/java` (`de.jlo.talendcomp.excel`): the runtime library. Generated job code calls these classes by fully qualified name.
- `src/main/components/<Name>/`: `<Name>_java.xml` (descriptor), `*.javajet` (code-generation templates), `<Name>_messages.properties` (labels, `LONG_NAME` required) and the icon. A parameter change usually touches all three plus the library.
- Message properties exist in English, German (`_de`) and French (`_fr`); change labels in all of them.
- Components: tFileExcelWorkbookOpen, tFileExcelWorkbookSave, tFileExcelSheetInput, tFileExcelSheetInputUnpivot, tFileExcelSheetOutput, tFileExcelSheetList, tFileExcelReferencedCellInput, tFileExcelReferencedCellOutput, tFileExcelNamedCellInput, tFileExcelNamedCellOutput. Each has its own plugin `<execution>` in `pom.xml`.
  Only tFileExcelWorkbookOpen bundles the jars; the others set `noJars` and need a jar-bundling component in the same job.
- Generated at `install`, do not hand-edit: the `<IMPORTS>` block and HEADER `VERSION`/`RELEASE_DATE` in `_java.xml`, and jars in the component folders. Bump the version in `pom.xml`.
