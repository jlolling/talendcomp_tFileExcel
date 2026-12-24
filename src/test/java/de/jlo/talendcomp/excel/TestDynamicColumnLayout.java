package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertArrayEquals;
import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertTrue;

import java.util.Arrays;

import org.junit.Test;

import routines.system.Dynamic;
import routines.system.DynamicMetadata;

public class TestDynamicColumnLayout {

	static Dynamic dynamic(String[] names, Object... values) {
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

	/** schema: id, dyn, amount; the Dynamic column has 3 columns a, b, c */
	private static DynamicColumnLayout layoutInTheMiddle() {
		DynamicColumnLayout layout = new DynamicColumnLayout(1, 3);
		layout.setDynamicColumnCount(3);
		return layout;
	}

	@Test
	public void testIndexMapping() {
		DynamicColumnLayout layout = layoutInTheMiddle();
		assertEquals(5, layout.getDataColumnCount());
		int[] expectedSchemaIndex = {0, 1, 1, 1, 2};
		for (int dataIndex = 0; dataIndex < 5; dataIndex++) {
			assertEquals("data column " + dataIndex, expectedSchemaIndex[dataIndex], layout.toSchemaColumnIndex(dataIndex));
		}
		assertFalse(layout.isDynamicDataColumn(0));
		assertTrue(layout.isDynamicDataColumn(1));
		assertTrue(layout.isDynamicDataColumn(3));
		assertFalse(layout.isDynamicDataColumn(4));
		assertEquals(2, layout.toDynamicColumnIndex(3));
		assertEquals(Arrays.asList(0), layout.toDataColumnIndexes(0));
		assertEquals(Arrays.asList(1, 2, 3), layout.toDataColumnIndexes(1));
		assertEquals(Arrays.asList(4), layout.toDataColumnIndexes(2));
		// indexes outside of the schema are kept
		assertEquals(Arrays.asList(4, 1, 2, 3, 7), layout.toDataColumnIndexes(Arrays.asList(2, 1, 7)));
	}

	@Test
	public void testExpandValuesAndHeader() {
		DynamicColumnLayout layout = layoutInTheMiddle();
		Dynamic d = dynamic(new String[] {"a", "b", "c"}, "x", 2, null);
		assertArrayEquals(new Object[] {1, "x", 2, null, 9.5d}, layout.expandValues(new Object[] {1, d, 9.5d}));
		assertArrayEquals(new Object[] {1, null, null, null, 9.5d}, layout.expandValues(new Object[] {1, null, 9.5d}));
		assertArrayEquals(new Object[] {"id", "a", "b", "c", "amount"}, layout.expandHeader(new Object[] {"id", null, "amount"}, d));
	}

	@Test
	public void testDynamicFirstAndLastAndEmpty() {
		DynamicColumnLayout first = new DynamicColumnLayout(0, 2);
		first.setDynamicColumnCount(2);
		assertArrayEquals(new Object[] {"x", "y", 7}, first.expandValues(new Object[] {dynamic(new String[] {"a", "b"}, "x", "y"), 7}));
		DynamicColumnLayout last = new DynamicColumnLayout(1, 2);
		last.setDynamicColumnCount(2);
		assertArrayEquals(new Object[] {7, "x", "y"}, last.expandValues(new Object[] {7, dynamic(new String[] {"a", "b"}, "x", "y")}));
		DynamicColumnLayout empty = new DynamicColumnLayout(1, 3);
		empty.setDynamicColumnCount(0);
		assertArrayEquals(new Object[] {1, 9.5d}, empty.expandValues(new Object[] {1, dynamic(new String[0]), 9.5d}));
		assertEquals(Arrays.asList(), empty.toDataColumnIndexes(1));
		assertEquals(0, empty.toSchemaColumnIndex(0));
		assertEquals(2, empty.toSchemaColumnIndex(1));
	}

	@Test(expected = IllegalStateException.class)
	public void testNotInitialized() {
		new DynamicColumnLayout(1, 3).toSchemaColumnIndex(0);
	}

	@Test(expected = IllegalStateException.class)
	public void testCountCannotChange() {
		DynamicColumnLayout layout = layoutInTheMiddle();
		layout.setDynamicColumnCount(4);
	}

	@Test(expected = IllegalArgumentException.class)
	public void testValueIsNotDynamic() {
		layoutInTheMiddle().expandValues(new Object[] {1, "no dynamic", 9.5d});
	}

	@Test(expected = IllegalArgumentException.class)
	public void testWrongNumberOfValues() {
		layoutInTheMiddle().expandValues(new Object[] {1, null});
	}

}
