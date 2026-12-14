package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNull;
import static org.junit.Assert.assertThrows;
import static org.junit.Assert.assertTrue;

import org.junit.Before;
import org.junit.Test;

public class TestExcelSheetInputUnpivot {

	SpreadsheetInput tFileExcelSheetInput_2 = null;
	
	@Before
	public void testReadXls() throws Exception {
		String path = TestUtil.getTestFile("test_unpivot.xlsx");
		System.out.println("Use test file: " + path);
		System.out.println(System.getProperty("java.version"));
		tFileExcelSheetInput_2 = new SpreadsheetInput();
		tFileExcelSheetInput_2.setInputFile(path);
		tFileExcelSheetInput_2.initializeWorkbook();
		tFileExcelSheetInput_2.useSheet(0, true);
		tFileExcelSheetInput_2.setStopAtMissingRow(true);
		// configure cell positions
		tFileExcelSheetInput_2.setDataColumnPosition(0, "A");
		tFileExcelSheetInput_2.setFormatLocale("en", true);
		tFileExcelSheetInput_2.setDefaultDateFormat("yyyy-MM-dd HH:mm:ss");
		tFileExcelSheetInput_2.setReturnURLInsteadOfName(false);
		tFileExcelSheetInput_2.setConcatenateLabelUrl(false);
	}

	@Test
	public void testUnpivot1() throws Exception {
		tFileExcelSheetInput_2.setRowStartIndex(2);
		SpreadsheetInputUnpivot up = new SpreadsheetInputUnpivot();
		up.setHeaderRowIndex(2-1);
		up.setUnpivotColumnRangeStartIndex(0);
		int count = 0;
		while (tFileExcelSheetInput_2.readNextRow()) {
			String agStr = tFileExcelSheetInput_2.getStringCellValue(0, true, true, false);
			System.out.println(agStr);
			up.checkAndInitialize(tFileExcelSheetInput_2);
			up.normalizeValuesOfCurrentRow();
			while (up.nextNormalizedRow()) {
				System.out.print("row-index: " + up.getCurrentOriginalRowIndex());
				System.out.print(" column-index: " + up.getCurrentOriginalColumnIndex());
				System.out.print(" header: " + up.getCurrentHeaderAsString());
				System.out.println(" value: " + up.getCurrentValueAsLong());
				count++;
			}
		}
		assertEquals(12, count);
	}
	
	@Test
	public void testUnpivot2() throws Exception {
		tFileExcelSheetInput_2.setRowStartIndex(9);
		SpreadsheetInputUnpivot up = new SpreadsheetInputUnpivot();
		up.setHeaderRowIndex(9-1);
		up.setUnpivotColumnRangeStartIndex("D");
		up.setUnpivotColumnRangeEndIndex("E");
		int count = 0;
		while (tFileExcelSheetInput_2.readNextRow()) {
			String agStr = tFileExcelSheetInput_2.getStringCellValue(0, true, true, false);
			System.out.println(agStr);
			up.checkAndInitialize(tFileExcelSheetInput_2);
			up.normalizeValuesOfCurrentRow();
			while (up.nextNormalizedRow()) {
				System.out.print("row-index: " + up.getCurrentOriginalRowIndex());
				System.out.print(" column-index: " + up.getCurrentOriginalColumnIndex());
				System.out.print(" header: " + up.getCurrentHeaderAsString());
				System.out.println(" value: " + up.getCurrentValueAsLong());
				count++;
			}
		}
		assertEquals(6, count);
	}

	@Test(timeout = 10000)
	public void testUnpivotMissingHeaderRow() throws Exception {
		// header row behind the data: it does not exist
		// (before 14.1 the search ran until the column index overflowed, in 14.1 it delivered silently nothing)
		tFileExcelSheetInput_2.setRowStartIndex(2);
		SpreadsheetInputUnpivot up = new SpreadsheetInputUnpivot();
		up.setHeaderRowIndex(999);
		up.setUnpivotColumnRangeStartIndex(0);
		assertTrue(tFileExcelSheetInput_2.readNextRow());
		Exception e = assertThrows(Exception.class, () -> up.checkAndInitialize(tFileExcelSheetInput_2));
		System.out.println(e.getMessage());
		assertTrue(e.getMessage(), e.getMessage().startsWith("No header found in row 1000 of sheet \"Sheet1\" starting at column A: the row does not exist."));
		// reading the header must not add the missing row to the sheet
		assertNull(tFileExcelSheetInput_2.sheet.getRow(999));
	}

	@Test
	public void testUnpivotEmptyHeaderRange() throws Exception {
		// the header row exists but has no header in the column range
		tFileExcelSheetInput_2.setRowStartIndex(2);
		SpreadsheetInputUnpivot up = new SpreadsheetInputUnpivot();
		up.setHeaderRowIndex(2-1);
		up.setUnpivotColumnRangeStartIndex("H");
		up.setUnpivotColumnRangeEndIndex("J");
		assertTrue(tFileExcelSheetInput_2.readNextRow());
		Exception e = assertThrows(Exception.class, () -> up.checkAndInitialize(tFileExcelSheetInput_2));
		System.out.println(e.getMessage());
		assertTrue(e.getMessage(), e.getMessage().startsWith("No header found in row 2 of sheet \"Sheet1\" starting at column H until column J: the header cells are empty."));
	}

}
