package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

import java.io.File;
import java.io.FileInputStream;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.Arrays;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.junit.BeforeClass;
import org.junit.Test;
import org.talend.core.model.metadata.IMetadataColumn;
import org.talend.core.model.metadata.types.JavaTypesManager;

import de.jlo.talendcomp.excel.TestSheetOutputGenerated.ExcelJob;
import de.jlo.talendcomp.javajet.JavaSourceCompiler;
import de.jlo.talendcomp.javajet.JetComponent;
import de.jlo.talendcomp.javajet.mock.FakeConnection;
import de.jlo.talendcomp.javajet.mock.FakeMetadataTable;
import de.jlo.talendcomp.javajet.mock.FakeNode;
import de.jlo.talendcomp.javajet.mock.FakeProcess;

/**
 * Generates a job with a Dynamic column from the real templates (mock-talend-javajet), compiles and runs it:
 *
 * <pre>
 * tFileExcelWorkbookOpen_1: create an empty XLSX workbook
 * tFixedFlowInput_1 --row1--&gt; tFileExcelSheetOutput_1: sheet "data", header row,
 *     schema id (Integer), attributes (Dynamic), amount (Double, pattern "0.00")
 * tFileExcelWorkbookSave_1: save the workbook to the file given by the test
 * </pre>
 */
public class TestSheetOutputDynamicGenerated {

	private static Class<?> jobClass;

	@BeforeClass
	public static void generateJob() {
		Path components = Paths.get("src/main/components");
		JetComponent open = JetComponent.load(components.resolve("tFileExcelWorkbookOpen"));
		JetComponent output = JetComponent.load(components.resolve("tFileExcelSheetOutput"));
		JetComponent save = JetComponent.load(components.resolve("tFileExcelWorkbookSave"));

		FakeProcess process = new FakeProcess("excel_dynamic_job");
		FakeNode openNode = process.addNode(open.createNode("tFileExcelWorkbookOpen_1"));
		openNode.setParam("CREATE_EMPTY_WORKBOOK", true);
		openNode.setParam("SPREADSHEET_TYPE", "XLSX");

		FakeMetadataTable schema = new FakeMetadataTable("schema")
				.addColumn("id", "id_Integer", false)
				.addColumn("attributes", "id_Dynamic")
				.addColumn("amount", "id_Double");
		// the pattern of the Dynamic column must not become the format of its columns
		schema.getListColumns().get(1).setPattern("\"dd-MM-yyyy\"");
		schema.getListColumns().get(2).setPattern("\"0.00\"");
		FakeNode input = process.addNode(new FakeNode("tFixedFlowInput_1", "tFixedFlowInput")).setSchema(schema.copy("tFixedFlowInput_1"));
		FakeNode outputNode = process.addNode(output.createNode("tFileExcelSheetOutput_1")).setSchema(schema.copy("tFileExcelSheetOutput_1"));
		outputNode.setParam("WORKBOOK", "tFileExcelWorkbookOpen_1");
		outputNode.setParam("SHEET_NAME", "\"data\"");
		outputNode.setParam("INCLUDE_HEADER", true);
		FakeConnection.connect(input, outputNode, "row1");

		FakeNode saveNode = process.addNode(save.createNode("tFileExcelWorkbookSave_1"));
		saveNode.setParam("WORKBOOK", "tFileExcelWorkbookOpen_1");
		saveNode.setParam("FILENAME", "outputFile");

		StringBuilder src = new StringBuilder();
		src.append("package jobgen;\n");
		src.append("public class ExcelDynamicJob implements ").append(ExcelJob.class.getCanonicalName()).append(" {\n");
		src.append("public final java.util.Map<String, Object> globalMap = new java.util.HashMap<>();\n");
		src.append("public java.util.Map<String, Object> getGlobalMap() { return globalMap; }\n");
		src.append(TestSheetOutputGenerated.rowStruct("row1", schema));
		src.append("public void run(java.util.List<Object[]> rows, String outputFile) throws Exception {\n");
		open.generateAll(openNode).values().forEach(src::append);
		src.append(output.generate(JetComponent.BEGIN, outputNode));
		src.append("for (Object[] values : rows) {\n");
		src.append("row1Struct row1 = new row1Struct();\n");
		int i = 0;
		for (IMetadataColumn col : schema.getListColumns()) {
			src.append("row1.").append(col.getLabel()).append(" = (")
					.append(JavaTypesManager.getTypeToGenerate(col.getTalendType(), true)).append(") values[").append(i++).append("];\n");
		}
		src.append(output.generate(JetComponent.MAIN, outputNode));
		src.append("}\n");
		src.append(output.generate(JetComponent.END, outputNode));
		save.generateAll(saveNode).values().forEach(src::append);
		src.append("}\n");
		src.append("}\n");
		String code = src.toString();
		assertTrue("Dynamic column not declared:\n" + code, code.contains(".setDynamicColumn(1, 3);"));
		assertTrue("header not deferred:\n" + code, code.contains(".setDynamicSchemaHeader(header_tFileExcelSheetOutput_1);"));
		assertTrue("pattern of the Dynamic column used as format:\n" + code, code.contains(".setDataFormat(1,") == false);
		try {
			jobClass = new JavaSourceCompiler().compile("jobgen.ExcelDynamicJob", code);
		} catch (RuntimeException e) {
			throw new IllegalStateException(e.getMessage() + "\n----- generated job:\n" + TestSheetOutputGenerated.withLineNumbers(code), e);
		}
	}

	@Test
	public void testWriteSheetWithDynamicColumn() throws Exception {
		String[] names = {"color", "weight"};
		String outputFile = TestUtil.getOutputFile("generated_sheet_output_dynamic.xlsx");
		new File(outputFile).delete();
		ExcelJob job = (ExcelJob) jobClass.getDeclaredConstructor().newInstance();
		job.run(Arrays.asList(
				new Object[] { 1, TestDynamicColumnLayout.dynamic(names, "red", 1.25d), 10.5d },
				new Object[] { 2, TestDynamicColumnLayout.dynamic(names, "blue", 2.5d), 20d }), outputFile);
		assertTrue("file not written: " + outputFile, new File(outputFile).exists());
		try (FileInputStream in = new FileInputStream(outputFile); Workbook wb = WorkbookFactory.create(in)) {
			Sheet sheet = wb.getSheet("data");
			Row header = sheet.getRow(0);
			assertEquals("id", header.getCell(0).getStringCellValue());
			assertEquals("color", header.getCell(1).getStringCellValue());
			assertEquals("weight", header.getCell(2).getStringCellValue());
			assertEquals("amount", header.getCell(3).getStringCellValue());
			Row r1 = sheet.getRow(1);
			assertEquals(1, (int) r1.getCell(0).getNumericCellValue());
			assertEquals("red", r1.getCell(1).getStringCellValue());
			assertEquals(1.25d, r1.getCell(2).getNumericCellValue(), 0.0001d);
			assertEquals(10.5d, r1.getCell(3).getNumericCellValue(), 0.0001d);
			// the format of amount is on the moved column, the Dynamic columns got no date format
			assertEquals("0.00", r1.getCell(3).getCellStyle().getDataFormatString());
			assertEquals("General", r1.getCell(2).getCellStyle().getDataFormatString());
			Row r2 = sheet.getRow(2);
			assertEquals("blue", r2.getCell(1).getStringCellValue());
			assertEquals(20d, r2.getCell(3).getNumericCellValue(), 0.0001d);
			assertEquals(2, sheet.getLastRowNum());
		}
	}

	@Test
	public void testNoRecordNoHeader() throws Exception {
		String outputFile = TestUtil.getOutputFile("generated_sheet_output_dynamic_empty.xlsx");
		new File(outputFile).delete();
		ExcelJob job = (ExcelJob) jobClass.getDeclaredConstructor().newInstance();
		job.run(Arrays.<Object[]>asList(), outputFile);
		try (FileInputStream in = new FileInputStream(outputFile); Workbook wb = WorkbookFactory.create(in)) {
			Sheet sheet = wb.getSheet("data");
			assertTrue("no row expected without records", sheet.getRow(0) == null);
		}
	}

}
