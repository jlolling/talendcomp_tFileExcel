package de.jlo.talendcomp.excel;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertTrue;

import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;

import org.junit.BeforeClass;
import org.junit.Test;

import de.jlo.talendcomp.javajet.JetComponent;
import de.jlo.talendcomp.javajet.JetTemplateException;
import de.jlo.talendcomp.javajet.mock.FakeConnection;
import de.jlo.talendcomp.javajet.mock.FakeMetadataTable;
import de.jlo.talendcomp.javajet.mock.FakeNode;
import de.jlo.talendcomp.javajet.mock.FakeProcess;

/**
 * Translates and compiles all javajet templates (mock-talend-javajet) and generates
 * every phase with the default settings of the component: once without schema and
 * connections, once wired with a schema, an incoming and an outgoing connection.
 * Finds errors in the template code that otherwise only show up in Talend Studio,
 * and templates reading parameters the _java.xml does not declare.
 */
public class TestTemplates {

	private static Map<String, JetComponent> components;

	@BeforeClass
	public static void loadComponents() {
		components = JetComponent.loadAll(Paths.get("src/main/components"));
	}

	@Test
	public void testAllComponentsLoaded() {
		assertEquals(10, components.size());
	}

	private static FakeNode createWiredNode(JetComponent component) {
		FakeProcess job = new FakeProcess("job");
		FakeMetadataTable schema = new FakeMetadataTable("schema")
				.addColumn("id", "id_Integer", false)
				.addColumn("name", "id_String")
				.addColumn("created", "id_Date");
		FakeNode source = job.addNode(new FakeNode("tSource_1", "tSource")).setSchema(schema.copy("tSource_1"));
		FakeNode node = job.addNode(component.createNode(component.getComponentName() + "_1")).setSchema(schema.copy(component.getComponentName() + "_1"));
		FakeNode target = job.addNode(new FakeNode("tTarget_1", "tTarget"));
		FakeConnection.connect(source, node, "row1");
		FakeConnection.connect(node, target, "row2");
		return node;
	}

	@Test
	public void testGenerateWithDefaults() {
		List<String> errors = new ArrayList<>();
		for (JetComponent component : components.values()) {
			for (String phase : component.getPhases()) {
				try {
					component.generate(phase, component.createNode(component.getComponentName() + "_1"));
				} catch (JetTemplateException e) {
					errors.add(component.getComponentName() + " " + phase + " (not connected): " + e.getMessage());
				}
				try {
					component.generate(phase, createWiredNode(component));
				} catch (JetTemplateException e) {
					errors.add(component.getComponentName() + " " + phase + " (connected): " + e.getMessage());
				}
			}
		}
		assertTrue(String.join("\n", errors), errors.isEmpty());
	}

}
