package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

import java.io.File;
import java.io.FileInputStream;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.text.SimpleDateFormat;
import java.util.Arrays;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.junit.BeforeClass;
import org.junit.Test;
import org.talend.core.model.metadata.IMetadataColumn;
import org.talend.core.model.metadata.types.JavaTypesManager;

import de.jlo.talendcomp.javajet.JavaSourceCompiler;
import de.jlo.talendcomp.javajet.JetComponent;
import de.jlo.talendcomp.javajet.mock.FakeConnection;
import de.jlo.talendcomp.javajet.mock.FakeMetadataTable;
import de.jlo.talendcomp.javajet.mock.FakeNode;
import de.jlo.talendcomp.javajet.mock.FakeProcess;

/**
 * Generates the job code of a small job from the real templates (mock-talend-javajet),
 * compiles and runs it:
 *
 * <pre>
 * tFileExcelWorkbookOpen_1: create an empty XLSX workbook
 * tFixedFlowInput_1 --row1--&gt; tFileExcelSheetOutput_1: sheet "data", header row, columns id, name, created, amount
 * tFileExcelWorkbookSave_1: save the workbook to the file given by the test
 * </pre>
 */
public class TestSheetOutputGenerated {

	/**
	 * Implemented by the compiled job class. A row is an Object[] with the values in schema order.
	 */
	public interface ExcelJob {

		Map<String, Object> getGlobalMap();

		void run(List<Object[]> rows, String outputFile) throws Exception;

	}

	private static Class<?> jobClass;

	@BeforeClass
	public static void generateJob() {
		Path components = Paths.get("src/main/components");
		JetComponent open = JetComponent.load(components.resolve("tFileExcelWorkbookOpen"));
		JetComponent output = JetComponent.load(components.resolve("tFileExcelSheetOutput"));
		JetComponent save = JetComponent.load(components.resolve("tFileExcelWorkbookSave"));

		FakeProcess process = new FakeProcess("excel_job");
		FakeNode openNode = process.addNode(open.createNode("tFileExcelWorkbookOpen_1"));
		openNode.setParam("CREATE_EMPTY_WORKBOOK", true);
		openNode.setParam("SPREADSHEET_TYPE", "XLSX");

		FakeMetadataTable schema = new FakeMetadataTable("schema")
				.addColumn("id", "id_Integer", false)
				.addColumn("name", "id_String")
				.addColumn("created", "id_Date")
				.addColumn("amount", "id_Double");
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
		src.append("public class ExcelJob implements ").append(ExcelJob.class.getCanonicalName()).append(" {\n");
		src.append("public final java.util.Map<String, Object> globalMap = new java.util.HashMap<>();\n");
		src.append("public java.util.Map<String, Object> getGlobalMap() { return globalMap; }\n");
		src.append(rowStruct("row1", schema));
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
		try {
			jobClass = new JavaSourceCompiler().compile("jobgen.ExcelJob", src.toString());
		} catch (RuntimeException e) {
			throw new IllegalStateException(e.getMessage() + "\n----- generated job:\n" + withLineNumbers(src.toString()), e);
		}
	}

	/**
	 * The row class as Studio generates it (rowXStruct).
	 */
	private static String rowStruct(String connName, FakeMetadataTable table) {
		StringBuilder sb = new StringBuilder("public static class " + connName + "Struct {\n");
		for (IMetadataColumn col : table.getListColumns()) {
			sb.append("  public ").append(JavaTypesManager.getTypeToGenerate(col.getTalendType(), col.isNullable()))
					.append(' ').append(col.getLabel()).append(";\n");
		}
		return sb.append("}\n").toString();
	}

	private static String withLineNumbers(String source) {
		StringBuilder sb = new StringBuilder();
		String[] lines = source.split("\n");
		for (int i = 0; i < lines.length; i++) {
			sb.append(String.format("%4d ", i + 1)).append(lines[i]).append('\n');
		}
		return sb.toString();
	}

	@Test
	public void testWriteSheet() throws Exception {
		SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd");
		String outputFile = TestUtil.getOutputFile("generated_sheet_output.xlsx");
		new File(outputFile).delete();
		ExcelJob job = (ExcelJob) jobClass.getDeclaredConstructor().newInstance();
		job.run(Arrays.asList(
				new Object[] { 1, "Anna", sdf.parse("2026-01-15"), 10.5d },
				new Object[] { 2, null, sdf.parse("2026-02-28"), null },
				new Object[] { 3, "Carl", null, 99.25d }), outputFile);
		assertTrue("file not written: " + outputFile, new File(outputFile).exists());
		try (FileInputStream in = new FileInputStream(outputFile); Workbook wb = WorkbookFactory.create(in)) {
			Sheet sheet = wb.getSheet("data");
			assertTrue("sheet data missing", sheet != null);
			Row header = sheet.getRow(0);
			assertEquals("id", header.getCell(0).getStringCellValue());
			assertEquals("name", header.getCell(1).getStringCellValue());
			assertEquals("created", header.getCell(2).getStringCellValue());
			assertEquals("amount", header.getCell(3).getStringCellValue());
			Row r1 = sheet.getRow(1);
			assertEquals(1, (int) r1.getCell(0).getNumericCellValue());
			assertEquals("Anna", r1.getCell(1).getStringCellValue());
			assertEquals(sdf.parse("2026-01-15"), r1.getCell(2).getDateCellValue());
			assertEquals(10.5d, r1.getCell(3).getNumericCellValue(), 0.0001d);
			Row r3 = sheet.getRow(3);
			assertEquals(3, (int) r3.getCell(0).getNumericCellValue());
			assertEquals(99.25d, r3.getCell(3).getNumericCellValue(), 0.0001d);
			assertEquals(3, sheet.getLastRowNum());
		}
	}

}
