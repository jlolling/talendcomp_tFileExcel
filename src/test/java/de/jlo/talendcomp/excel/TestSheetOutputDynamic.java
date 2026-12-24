package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertTrue;
import static org.junit.Assert.fail;

import org.apache.poi.ss.usermodel.CellType;
import org.apache.poi.ss.usermodel.Sheet;
import org.junit.Test;

import routines.system.Dynamic;
import routines.system.DynamicMetadata;

public class TestSheetOutputDynamic {

	private static Dynamic createDynamic(String[] names, Object[] values) {
		Dynamic d = new Dynamic();
		for (String name : names) {
			DynamicMetadata m = new DynamicMetadata();
			m.setName(name);
			d.metadatas.add(m);
		}
		for (Object value : values) {
			d.addColumnValue(value);
		}
		return d;
	}

	private static SpreadsheetOutput createOutput(boolean firstRowIsHeader) throws Exception {
		SpreadsheetFile open = new SpreadsheetFile();
		open.setCreateStreamingXMLWorkbook(false);
		open.createEmptyXLSXWorkbook();
		open.initializeWorkbook();
		SpreadsheetOutput out = new SpreadsheetOutput();
		out.setWorkbook(open.getWorkbook());
		out.setTargetSheetName("dynamic");
		out.resetCache();
		out.setRowStartIndex(0);
		out.setFirstRowIsHeader(firstRowIsHeader);
		out.setColumnStart("A");
		return out;
	}

	private static String text(Sheet sheet, int row, int col) {
		return sheet.getRow(row).getCell(col).getStringCellValue();
	}

	@Test
	public void testWriteDynamicWithHeader() throws Exception {
		String[] names = {"id", "name"};
		SpreadsheetOutput out = createOutput(true);
		out.writeRow(createDynamic(names, new Object[] {"1", "first"}));
		out.writeRow(createDynamic(names, new Object[] {"2", "second"}));
		Sheet sheet = out.getWorkbook().getSheet("dynamic");
		assertEquals("id", text(sheet, 0, 0));
		assertEquals("name", text(sheet, 0, 1));
		assertEquals("first record must not be lost", "1", text(sheet, 1, 0));
		assertEquals("first", text(sheet, 1, 1));
		assertEquals("2", text(sheet, 2, 0));
		assertEquals("second", text(sheet, 2, 1));
		assertNull(sheet.getRow(3));
	}

	@Test
	public void testWriteDynamicWithoutHeader() throws Exception {
		String[] names = {"id", "name"};
		SpreadsheetOutput out = createOutput(false);
		out.writeRow(createDynamic(names, new Object[] {"1", "first"}));
		out.writeRow(createDynamic(names, new Object[] {"2", "second"}));
		Sheet sheet = out.getWorkbook().getSheet("dynamic");
		assertEquals("1", text(sheet, 0, 0));
		assertEquals("first", text(sheet, 0, 1));
		assertEquals("2", text(sheet, 1, 0));
		assertEquals("second", text(sheet, 1, 1));
		assertNull(sheet.getRow(2));
	}


	/** schema id, dyn (Dynamic), amount as tFileExcelSheetOutput sets it up */
	private static SpreadsheetOutput createSchemaOutput(boolean header) throws Exception {
		SpreadsheetOutput out = createOutput(header);
		out.setDataFormat(2, "#,##0.000"); // amount
		out.setAutoSizeColumn(2);
		out.setDynamicColumn(1, 3);
		if (header) {
			out.setDynamicSchemaHeader(new Object[] {"id", "dyn", "amount"});
		}
		return out;
	}

	@Test
	public void testDynamicColumnBetweenFixedColumns() throws Exception {
		String[] names = {"a", "b"};
		SpreadsheetOutput out = createSchemaOutput(true);
		out.writeRow(new Object[] {1, createDynamic(names, new Object[] {"x1", 11}), 1.5d});
		out.writeRow(new Object[] {2, createDynamic(names, new Object[] {"x2", 12}), 2.5d});
		out.writeRow(new Object[] {3, null, 3.5d});
		Sheet sheet = out.getWorkbook().getSheet("dynamic");
		assertEquals("id", text(sheet, 0, 0));
		assertEquals("a", text(sheet, 0, 1));
		assertEquals("b", text(sheet, 0, 2));
		assertEquals("amount", text(sheet, 0, 3));
		assertEquals(1, (int) sheet.getRow(1).getCell(0).getNumericCellValue());
		assertEquals("x1", text(sheet, 1, 1));
		assertEquals(11, (int) sheet.getRow(1).getCell(2).getNumericCellValue());
		assertEquals(1.5d, sheet.getRow(1).getCell(3).getNumericCellValue(), 0.0001d);
		assertEquals("x2", text(sheet, 2, 1));
		// a null Dynamic gives empty cells
		assertEquals(CellType.BLANK, sheet.getRow(3).getCell(1).getCellType());
		assertEquals(CellType.BLANK, sheet.getRow(3).getCell(2).getCellType());
		assertEquals(3.5d, sheet.getRow(3).getCell(3).getNumericCellValue(), 0.0001d);
		assertNull(sheet.getRow(4));
		// the format of amount moved with the column
		assertEquals("#,##0.000", sheet.getRow(1).getCell(3).getCellStyle().getDataFormatString());
		assertEquals(4, out.getDynamicColumnLayout().getDataColumnCount());
		out.setupColumnSize();
		assertTrue("amount column was not auto sized", sheet.getColumnWidth(3) != sheet.getDefaultColumnWidth() * 256);
	}

	@Test
	public void testDynamicColumnInColumnMode() throws Exception {
		SpreadsheetOutput out = createSchemaOutput(true);
		out.writeColumn(new Object[] {1, createDynamic(new String[] {"a"}, new Object[] {"x1"}), 1.5d});
		Sheet sheet = out.getWorkbook().getSheet("dynamic");
		assertEquals("id", text(sheet, 0, 0));
		assertEquals("a", text(sheet, 1, 0));
		assertEquals("amount", text(sheet, 2, 0));
		assertEquals("x1", text(sheet, 1, 1));
		assertEquals(1.5d, sheet.getRow(2).getCell(1).getNumericCellValue(), 0.0001d);
	}

	@Test
	public void testDynamicColumnCountChanges() throws Exception {
		SpreadsheetOutput out = createSchemaOutput(false);
		out.writeRow(new Object[] {1, createDynamic(new String[] {"a", "b"}, new Object[] {"x", "y"}), 1.5d});
		try {
			out.writeRow(new Object[] {2, createDynamic(new String[] {"a"}, new Object[] {"x"}), 2.5d});
			fail("different number of Dynamic columns not detected");
		} catch (Exception e) {
			assertTrue(e.getMessage(), e.getMessage().contains("has 1 columns but in the first record it had 2"));
		}
	}

	@Test
	public void testFirstDynamicIsNull() throws Exception {
		SpreadsheetOutput out = createSchemaOutput(true);
		try {
			out.writeRow(new Object[] {1, null, 1.5d});
			fail("null Dynamic in the first record not detected");
		} catch (Exception e) {
			assertTrue(e.getMessage(), e.getMessage().contains("first record is null"));
		}
	}

	@Test
	public void testDynamicWithIndividualPositions() throws Exception {
		SpreadsheetOutput out = createSchemaOutput(false);
		out.setDataColumnPosition(0, "C");
		try {
			out.writeRow(new Object[] {1, createDynamic(new String[] {"a"}, new Object[] {"x"}), 1.5d});
			fail("individual positions together with a Dynamic column not detected");
		} catch (Exception e) {
			assertTrue(e.getMessage(), e.getMessage().contains("Individual column positions"));
		}
	}

}
