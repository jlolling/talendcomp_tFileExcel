package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNull;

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

}
