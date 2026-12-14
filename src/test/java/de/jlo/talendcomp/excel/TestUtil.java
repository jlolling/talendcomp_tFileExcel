package de.jlo.talendcomp.excel;

import java.io.File;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.StandardCopyOption;

public class TestUtil {

	/**
	 * Base directory for the test files: input files are copied from the
	 * classpath (src/test/resources) into it, output files are written into it.
	 */
	public static final String TEST_DIR = "/tmp/talendcomp_tFileExcel_test";

	/**
	 * Copies a resource from src/test/resources into TEST_DIR (keeping its sub folders)
	 * and returns the absolute path of the copy. An existing copy is replaced.
	 * @param resourceName path relative to src/test/resources, e.g. "test9/template.xlsx"
	 */
	public static String getTestFile(String resourceName) throws Exception {
		String name = resourceName.startsWith("/") ? resourceName.substring(1) : resourceName;
		File outFile = new File(TEST_DIR, name);
		try (InputStream resourceStream = TestUtil.class.getResourceAsStream("/" + name)) {
			if (resourceStream == null) {
				throw new Exception("Test resource " + name + " not found in classpath.");
			}
			Files.createDirectories(outFile.getParentFile().toPath());
			Files.copy(resourceStream, outFile.toPath(), StandardCopyOption.REPLACE_EXISTING);
		}
		return outFile.getAbsolutePath();
	}

	/**
	 * Returns the absolute path of an output file in TEST_DIR and creates its parent folders.
	 * @param fileName path relative to TEST_DIR, e.g. "test9/result.xlsx"
	 */
	public static String getOutputFile(String fileName) throws Exception {
		File outFile = new File(TEST_DIR, fileName);
		Files.createDirectories(outFile.getParentFile().toPath());
		return outFile.getAbsolutePath();
	}

}
