/**
 * Copyright 2026 Jan Lolling jan.lolling@gmail.com
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package de.jlo.talendcomp.excel;

import java.util.ArrayList;
import java.util.Collection;
import java.util.List;

import routines.system.Dynamic;

/**
 * Maps the columns of a schema with one Dynamic column to the data columns of a sheet and back.
 * <p>
 * The Dynamic column at schema index <code>k</code> stands for <code>n</code> data columns.
 * Schema columns before <code>k</code> keep their index, the Dynamic column covers the data columns
 * <code>k .. k+n-1</code> and the schema columns after it are shifted by <code>n-1</code>.
 * <code>n</code> is known only at run time: for the output with the first record,
 * for the input from the header row.
 * <p>
 * The class knows nothing about POI and is used by the output (expand a record) and the input
 * (find the schema column of a sheet column).
 */
public class DynamicColumnLayout {

	private final int schemaColumnCount;
	private final int dynamicSchemaIndex;
	private int dynamicColumnCount = -1;

	/**
	 * @param dynamicSchemaIndex index of the Dynamic column in the schema
	 * @param schemaColumnCount number of schema columns including the Dynamic column
	 */
	public DynamicColumnLayout(int dynamicSchemaIndex, int schemaColumnCount) {
		if (schemaColumnCount < 1) {
			throw new IllegalArgumentException("schemaColumnCount must be at least 1");
		}
		if (dynamicSchemaIndex < 0 || dynamicSchemaIndex >= schemaColumnCount) {
			throw new IllegalArgumentException("dynamicSchemaIndex " + dynamicSchemaIndex + " is not within the " + schemaColumnCount + " schema columns");
		}
		this.dynamicSchemaIndex = dynamicSchemaIndex;
		this.schemaColumnCount = schemaColumnCount;
	}

	public int getSchemaColumnCount() {
		return schemaColumnCount;
	}

	public int getDynamicSchemaIndex() {
		return dynamicSchemaIndex;
	}

	/**
	 * @return true if the number of columns of the Dynamic column is known
	 */
	public boolean isInitialized() {
		return dynamicColumnCount >= 0;
	}

	public int getDynamicColumnCount() {
		checkInitialized();
		return dynamicColumnCount;
	}

	/**
	 * Sets the number of data columns the Dynamic column stands for. Can be set only once.
	 * @param dynamicColumnCount 0 or more
	 */
	public void setDynamicColumnCount(int dynamicColumnCount) {
		if (dynamicColumnCount < 0) {
			throw new IllegalArgumentException("dynamicColumnCount cannot be negative");
		}
		if (isInitialized() && this.dynamicColumnCount != dynamicColumnCount) {
			throw new IllegalStateException("The Dynamic column has already " + this.dynamicColumnCount + " columns");
		}
		this.dynamicColumnCount = dynamicColumnCount;
	}

	/**
	 * @return number of data columns: the fixed schema columns plus the columns of the Dynamic column
	 */
	public int getDataColumnCount() {
		checkInitialized();
		return schemaColumnCount - 1 + dynamicColumnCount;
	}

	/**
	 * @param dataColumnIndex index of the data column (0-based, relative to the first written column)
	 * @return true if the data column belongs to the Dynamic column
	 */
	public boolean isDynamicDataColumn(int dataColumnIndex) {
		checkInitialized();
		return dataColumnIndex >= dynamicSchemaIndex && dataColumnIndex < dynamicSchemaIndex + dynamicColumnCount;
	}

	/**
	 * @param dataColumnIndex index of the data column
	 * @return the schema column the data column belongs to (the Dynamic column for all its data columns)
	 */
	public int toSchemaColumnIndex(int dataColumnIndex) {
		checkInitialized();
		if (dataColumnIndex < dynamicSchemaIndex) {
			return dataColumnIndex;
		} else if (dataColumnIndex < dynamicSchemaIndex + dynamicColumnCount) {
			return dynamicSchemaIndex;
		} else {
			return dataColumnIndex - dynamicColumnCount + 1;
		}
	}

	/**
	 * @param dataColumnIndex index of a data column of the Dynamic column
	 * @return the index of this column within the Dynamic column (0 .. n-1)
	 */
	public int toDynamicColumnIndex(int dataColumnIndex) {
		if (isDynamicDataColumn(dataColumnIndex) == false) {
			throw new IllegalArgumentException("Data column " + dataColumnIndex + " does not belong to the Dynamic column");
		}
		return dataColumnIndex - dynamicSchemaIndex;
	}

	/**
	 * @param schemaColumnIndex index of the schema column
	 * @return the indexes of the data columns: one for a fixed column, all columns of the Dynamic column (possibly none)
	 */
	public List<Integer> toDataColumnIndexes(int schemaColumnIndex) {
		checkInitialized();
		if (schemaColumnIndex < 0 || schemaColumnIndex >= schemaColumnCount) {
			throw new IllegalArgumentException("schemaColumnIndex " + schemaColumnIndex + " is not within the " + schemaColumnCount + " schema columns");
		}
		List<Integer> result = new ArrayList<Integer>();
		if (schemaColumnIndex < dynamicSchemaIndex) {
			result.add(schemaColumnIndex);
		} else if (schemaColumnIndex == dynamicSchemaIndex) {
			for (int i = 0; i < dynamicColumnCount; i++) {
				result.add(dynamicSchemaIndex + i);
			}
		} else {
			result.add(schemaColumnIndex + dynamicColumnCount - 1);
		}
		return result;
	}

	/**
	 * Maps a list of schema column indexes (e.g. columns configured for auto size) to data column indexes.
	 * Indexes outside of the schema are kept as they are.
	 */
	public List<Integer> toDataColumnIndexes(Collection<Integer> schemaColumnIndexes) {
		List<Integer> result = new ArrayList<Integer>();
		for (Integer schemaColumnIndex : schemaColumnIndexes) {
			if (schemaColumnIndex == null) {
				continue;
			}
			if (schemaColumnIndex < 0 || schemaColumnIndex >= schemaColumnCount) {
				result.add(schemaColumnIndex);
			} else {
				for (Integer dataColumnIndex : toDataColumnIndexes(schemaColumnIndex.intValue())) {
					if (result.contains(dataColumnIndex) == false) {
						result.add(dataColumnIndex);
					}
				}
			}
		}
		return result;
	}

	/**
	 * Replaces the Dynamic value in a record by the values of its columns.
	 * A null Dynamic value gives null values.
	 * @param schemaValues values in schema order, the Dynamic column holds a routines.system.Dynamic
	 * @return values in data column order
	 */
	public Object[] expandValues(Object[] schemaValues) {
		Dynamic dynamic = getDynamic(schemaValues);
		Object[] dataValues = new Object[getDataColumnCount()];
		for (int dataColumnIndex = 0; dataColumnIndex < dataValues.length; dataColumnIndex++) {
			if (isDynamicDataColumn(dataColumnIndex)) {
				if (dynamic != null) {
					dataValues[dataColumnIndex] = dynamic.getColumnValue(toDynamicColumnIndex(dataColumnIndex));
				}
			} else {
				dataValues[dataColumnIndex] = schemaValues[toSchemaColumnIndex(dataColumnIndex)];
			}
		}
		return dataValues;
	}

	/**
	 * Builds the header: the given header values for the fixed columns and the column names of the Dynamic value.
	 * @param schemaHeader header values in schema order (the value at the Dynamic column is not used)
	 * @param dynamic the Dynamic value providing the column names
	 * @return header in data column order
	 */
	public Object[] expandHeader(Object[] schemaHeader, Dynamic dynamic) {
		checkLength(schemaHeader);
		Object[] dataHeader = new Object[getDataColumnCount()];
		for (int dataColumnIndex = 0; dataColumnIndex < dataHeader.length; dataColumnIndex++) {
			if (isDynamicDataColumn(dataColumnIndex)) {
				if (dynamic != null) {
					dataHeader[dataColumnIndex] = dynamic.getColumnMetadata(toDynamicColumnIndex(dataColumnIndex)).getName();
				}
			} else {
				dataHeader[dataColumnIndex] = schemaHeader[toSchemaColumnIndex(dataColumnIndex)];
			}
		}
		return dataHeader;
	}

	/**
	 * @param schemaValues values in schema order
	 * @return the Dynamic value or null
	 */
	public Dynamic getDynamic(Object[] schemaValues) {
		checkLength(schemaValues);
		Object value = schemaValues[dynamicSchemaIndex];
		if (value == null || value instanceof Dynamic) {
			return (Dynamic) value;
		}
		throw new IllegalArgumentException("The value of the Dynamic column " + dynamicSchemaIndex + " is not a routines.system.Dynamic but a " + value.getClass().getName());
	}

	private void checkLength(Object[] schemaValues) {
		if (schemaValues == null || schemaValues.length != schemaColumnCount) {
			throw new IllegalArgumentException("Expected " + schemaColumnCount + " schema values but got " + (schemaValues == null ? "null" : schemaValues.length));
		}
	}

	private void checkInitialized() {
		if (isInitialized() == false) {
			throw new IllegalStateException("The number of columns of the Dynamic column is not known yet");
		}
	}

}
