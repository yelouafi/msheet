import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, writeXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter, parseRuntimeXlsxWorkbook} from "../runtime";

function workbook(): XlsxCoreWorkbookRecord {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Data", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, rows: [], columns: [], merges: [], cells: []}]};
}

it("loads a decoded control-character sheet name with a warning, deterministic collision handling and intact formula references", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base,
    definedNames: [{name: "Bad\u0001Name", expression: "7"}],
    sheets: [{...base.sheets[0]!, name: "Da\u0001ta", cells: [{row: 0, col: 0, value: {kind: "number", value: 7}}]},
      {...base.sheets[0]!, name: "Da_ta", cells: [{row: 0, col: 0, formula: {kind: "ordinary", expression: "'Da\u0001ta'!A1"}, value: {kind: "number", value: 7}}]}],
  };
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  expect(imported.document.sheets["sheet-1"].name).toBe("Da_ta_1");
  expect(imported.document.sheets["sheet-2"].name).toBe("Da_ta");
  expect(imported.document.sheets["sheet-2"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-2"].cells[0].data.content).toEqual({kind: "formula", formula: "=Da_ta_1!A1"});
  expect(imported.document.results.cells["sheet-2"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-2"][0].data.value).toEqual({kind: "number", value: 7});
  expect(imported.document.namedRanges).toEqual({});
  expect(imported.warnings).toEqual([
    {code: "named-ranges", message: "An invalid workbook defined name was not imported."},
    {code: "unsupported-content", sheetName: "Da_ta_1", message: 'Worksheet "Da\\u0001ta" was renamed to "Da_ta_1" because its decoded name is not accepted by the runtime.'},
  ]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it.each([
  ["Bad_x0001_Table", "Bad\u0001Table", "Header"],
  ["Bad_x003A_Table", "Bad:Table", "Header"],
  ["ValidTable", "ValidTable", "_x000D_"],
])("skips rejected decoded table/column names (%s) without losing cells or failing the load", async (encoded, decoded, columnName) => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!,
    cells: [{row: 0, col: 0, value: {kind: "string", value: "Header"}}, {row: 1, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_z"}}],
    tables: [{id: 1, name: "OriginalTable", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, hasHeaders: true, showTotals: false, showFilterButtons: false,
      columns: [{id: 1, name: "Header"}], style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}]}]};
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  const xml = new TextDecoder().decode(parts.get("xl/tables/table1.xml"));
  parts.set("xl/tables/table1.xml", new TextEncoder().encode(xml.replaceAll("OriginalTable", encoded).replace('name="Header"', `name="${columnName}"`)));
  const imported = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
  expect(imported.document.tables).toEqual({});
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(2);
  expect(imported.document.results.cells["sheet-1"][1].data.value).toBe("a\rb\u0001_x0041_z");
  expect(imported.warnings).toEqual([{code: "tables-and-filters", sheetName: "Data", message: `Table ${JSON.stringify(decoded)} has an invalid decoded name or column name and was not imported.`}]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it.each([["include", false], ["exclude", false], ["include", "_x000D_"], ["include", "_x0009_"]] as const)("matches escaped Pivot shared items and worksheet strings for %s filters (rejected name: %s)", async (mode, rejectedName) => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base,
    pivotCaches: [{cacheId: 1, source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}}, refreshOnLoad: false,
      fields: [{name: "Category", sharedItems: [{value: {kind: "string", value: "\u0002"}}, {value: {kind: "string", value: "Other"}}]}, {name: "Amount", sharedItems: []}],
      records: [[{kind: "string", value: "\u0002"}, {kind: "number", value: 10}], [{kind: "string", value: "Other"}, {kind: "number", value: 20}]]}],
    sheets: [{...base.sheets[0]!, cells: [
      {row: 0, col: 0, value: {kind: "string", value: "Category"}}, {row: 0, col: 1, value: {kind: "string", value: "Amount"}},
      {row: 1, col: 0, value: {kind: "string", value: "\u0002"}}, {row: 1, col: 1, value: {kind: "number", value: 10}},
      {row: 2, col: 0, value: {kind: "string", value: "Other"}}, {row: 2, col: 1, value: {kind: "number", value: 20}},
    ], pivotTables: [{name: "Report", cacheId: 1, fieldCount: 2, dataFieldCount: 1, location: {start: {row: 0, col: 4}, end: {row: 1, col: 5}},
      rowFieldIndexes: [0], columnFieldIndexes: [], reportFieldIndexes: [], filters: [{kind: "axis", fieldIndex: 0, mode, sharedItemIndexes: [0]}],
      dataFields: [{fieldIndex: 1, name: "Total", aggregation: "sum"}], grandTotalMode: "off", subtotalFieldIndexes: [], reportLayout: "tabular", showItemsWithNoDataFieldIndexes: [], sort: [],
      style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}}]}],
  };
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  if (rejectedName) {
    const xml = new TextDecoder().decode(parts.get("xl/pivotTables/pivotTable1.xml"));
    parts.set("xl/pivotTables/pivotTable1.xml", new TextEncoder().encode(xml.replace('name="Report"', `name="${rejectedName}"`)));
  }
  const pkg = createOoxmlPackage(parts);
  expect(new TextDecoder().decode(pkg.parts.get("xl/sharedStrings.xml"))).toContain("_x0002_");
  expect(new TextDecoder().decode(pkg.parts.get("xl/pivotCache/pivotCacheDefinition1.xml"))).toContain('v="_x0002_"');
  const imported = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(pkg), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  if (rejectedName) {
    expect(imported.document.pivotTables).toEqual({});
    expect(imported.warnings).toEqual([{code: "pivot-tables", sheetName: "Data", message: rejectedName === "_x0009_" ? 'PivotTable "\\t" has an invalid decoded name and was not imported.' : 'PivotTable "\\r" has an invalid decoded name and was not imported.'}]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") loaded.runtime.dispose();
    return;
  }
  expect(imported.warnings).toEqual([]);
  expect(Object.keys(imported.document.pivotTables)).toEqual(["xlsx-pivot-table-1-1"]);
  expect(imported.document.pivotTables["xlsx-pivot-table-1-1"].definition.filters).toEqual([{id: "xlsx-pivot-table-1-1:filter:1", kind: "axisItems", mode: "exclude", fieldId: "xlsx-pivot-source-1:field:1", items: mode === "include" ? ["Other"] : ["\u0002"]}]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    const snapshot = loaded.runtime.snapshot();
    expect(snapshot.cell("sheet-1", {row: 1, col: 0})?.value).toBe("\u0002");
    expect(snapshot.cell("sheet-1", {row: 1, col: 4})?.value).toBe(mode === "include" ? "\u0002" : "Other");
    expect(snapshot.cell("sheet-1", {row: 1, col: 5})?.value).toEqual({kind: "number", value: mode === "include" ? 10 : 20});
    expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: ["xlsx-pivot-table-1-1"]})).toMatchObject({status: "committed"});
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 4})?.value).toBe(mode === "include" ? "\u0002" : "Other");
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 5})?.value).toEqual({kind: "number", value: mode === "include" ? 10 : 20});
  } finally {loaded.runtime.dispose();}
});

it("publishes standalone non-Xstring export warnings through the adapter and preserves CR in cell text", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!, cells: [{row: 0, col: 0, value: {kind: "string", value: "a\rb\u0001_x0041_z"}}],
    charts: [{name: "Chart", type: "column", zIndex: 1, anchor: {row: 3, col: 0, offsetX: 0, offsetY: 0, width: 300, height: 200},
      title: "_x0041_", showTitle: true, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true,
      series: [{valuesSource: {sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}}]}]}]};
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    const id = Object.keys(loaded.runtime.snapshot().document().sheetObjects)[0];
    expect(Object.keys(loaded.runtime.snapshot().document().sheetObjects)).toHaveLength(1);
    const object = loaded.runtime.snapshot().document().sheetObjects[id];
    if (object.kind !== "chart") throw new Error("Expected a chart fixture.");
    expect(await loaded.runtime.execute({kind: "chart.update", objectId: id, definition: {
      sheetId: object.sheetId, name: object.name, anchor: object.anchor, zIndex: object.zIndex,
      chart: {title: "_x0041_\u0001", type: "column", showTitle: true,
        series: [{valuesSource: {sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}}]},
    }})).toMatchObject({status: "committed"});
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    expect(exported.diagnostics).toEqual([{severity: "warning", code: "unsupported-content", sheetName: "Data", message: "Replaced forbidden XML characters in a:t#text with U+FFFD during export."}]);
    const reimported = await adapter.import(exported.bytes);
    expect(reimported.document.results.cells["sheet-1"][0].data.value).toBe("a\rb\u0001_x0041_z");
    expect(Object.values(reimported.document.sheetObjects)).toHaveLength(1);
    expect(Object.values(reimported.document.sheetObjects)[0]).toMatchObject({chart: {title: "_x0041_�"}});
    expect(reimported.diagnostics).toEqual([]);
  } finally {loaded.runtime.dispose();}
});

it("renames decoded table columns colliding at runtime and keeps cells through export and reload", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [{...base.sheets[0]!,
    cells: [{row: 0, col: 0, value: {kind: "string", value: "Header"}}, {row: 0, col: 1, value: {kind: "string", value: "\rHeader"}},
      {row: 1, col: 0, value: {kind: "number", value: 10}}, {row: 1, col: 1, value: {kind: "number", value: 20}}],
    tables: [{id: 1, name: "DataTable", hasHeaders: true, showTotals: false, showFilterButtons: false,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, columns: [{id: 1, name: "Header"}, {id: 2, name: "\rHeader"}],
      style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}],
  }]};
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(Object.keys(imported.document.tables)).toEqual(["xlsx-table-1-1"]);
  expect(imported.document.tables["xlsx-table-1-1"].columns.map(column => column.name)).toEqual(["Header", "Header_1"]);
  expect(imported.warnings).toEqual([{code: "tables-and-filters", sheetName: "Data", message: 'Table "DataTable" column "\\rHeader" was renamed to "Header_1" to keep names unique at runtime and on export.'}]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 10});
    expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 20});
    const exported = await adapter.export(loaded.runtime.snapshot().document());
    const reimported = await adapter.import(exported.bytes);
    expect(Object.values(reimported.document.tables)).toHaveLength(1);
    expect(Object.values(reimported.document.tables)[0].columns.map(column => column.name)).toEqual(["Header", "Header_1"]);
    expect(reimported.document.results.cells["sheet-1"]).toHaveLength(4);
    expect(reimported.document.results.cells["sheet-1"][3].data.value).toEqual({kind: "number", value: 20});
  } finally {loaded.runtime.dispose();}
});

it("reserves NFC sheet names during repair and retains formula references through export and reimport", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [
    {...base.sheets[0]!, name: "e\u0301\u0001", cells: [{row: 0, col: 0, value: {kind: "number", value: 7}}]},
    {...base.sheets[0]!, name: "é_", cells: [{row: 0, col: 0, formula: {kind: "ordinary", expression: "'e\u0301\u0001'!A1"}, value: {kind: "number", value: 7}}]},
  ]};
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source), {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
  expect(imported.document.sheets["sheet-1"].name).toBe("e\u0301__1");
  expect(imported.document.sheets["sheet-2"].name).toBe("é_");
  expect(imported.warnings).toEqual([{code: "unsupported-content", sheetName: "e\u0301__1", message: 'Worksheet "é\\u0001" was renamed to "é__1" because its decoded name is not accepted by the runtime.'}]);
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const exported = await adapter.export(imported.document);
  const reimported = await adapter.import(exported.bytes);
  expect(reimported.document.sheetOrder).toHaveLength(2);
  expect(reimported.document.sheets["sheet-2"].cells).toHaveLength(1);
  expect(reimported.document.sheets["sheet-2"].cells[0].data.content).toEqual({kind: "formula", formula: "='é__1'!A1"});
  expect(reimported.document.results.cells["sheet-2"]).toHaveLength(1);
  expect(reimported.document.results.cells["sheet-2"][0].data.value).toEqual({kind: "number", value: 7});
  const loaded = loadWorkbookRuntime(reimported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it.each(["sheet", "defined name", "table"])("handles %s names that collide only under runtime case folding", async kind => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base,
    definedNames: kind === "defined name" ? [{name: "Nß", expression: "1"}, {name: "NSS", expression: "2"}] : [],
    sheets: kind === "sheet" ? [{...base.sheets[0]!, name: "ß"}, {...base.sheets[0]!, name: "SS"}]
      : [{...base.sheets[0]!, tables: kind === "table" ? ["Tß", "TSS"].map((name, index) => ({id: index + 1, name,
        range: {start: {row: index * 3, col: 0}, end: {row: index * 3 + 1, col: 0}}, hasHeaders: true, showTotals: false, showFilterButtons: false,
        columns: [{id: 1, name: "Header"}], style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}})) : []}],
  };
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source));
  if (kind === "sheet") {
    expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2"]);
    expect(imported.document.sheets["sheet-2"].name).toBe("SS_1");
    expect(imported.warnings).toEqual([{code: "unsupported-content", sheetName: "SS_1", message: 'Worksheet "SS" was renamed to "SS_1" because its decoded name is not accepted by the runtime.'}]);
  } else if (kind === "defined name") {
    expect(Object.values(imported.document.namedRanges).map(name => name.name)).toEqual(["Nß"]);
    expect(imported.warnings).toEqual([{code: "named-ranges", message: 'Defined name "NSS" conflicts with another name at runtime or on export and was not imported.'}]);
  } else {
    expect(Object.values(imported.document.tables).map(table => table.name)).toEqual(["Tß"]);
    expect(imported.warnings).toEqual([{code: "tables-and-filters", sheetName: "Data", message: 'Table "TSS" conflicts with another name at runtime or on export and was not imported.'}]);
  }
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const reimported = await adapter.import((await adapter.export(imported.document)).bytes);
  expect(reimported.document.sheetOrder).toHaveLength(kind === "sheet" ? 2 : 1);
  expect(Object.values(reimported.document.namedRanges)).toHaveLength(kind === "defined name" ? 1 : 0);
  expect(Object.values(reimported.document.tables)).toHaveLength(kind === "table" ? 1 : 0);
});

it("preserves decoded defined-name comment boundary characters through adapter export", async () => {
  const source = {...workbook(), definedNames: [{name: "Named", expression: "1", comment: "\r\u0001Comment\u0001\r"}]};
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const imported = await adapter.import(await writeXlsx(source));
  expect(Object.values(imported.document.namedRanges)).toHaveLength(1);
  expect(Object.values(imported.document.namedRanges)[0].comment).toBe("\r\u0001Comment\u0001\r");
  const second = await adapter.import((await adapter.export(imported.document)).bytes);
  expect(Object.values(second.document.namedRanges)).toHaveLength(1);
  expect(Object.values(second.document.namedRanges)[0].comment).toBe("\r\u0001Comment\u0001\r");
});

it("checks table names against imported defined names using both boundary comparisons", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, definedNames: [{name: "Nß", expression: "1"}], sheets: [{...base.sheets[0]!,
    cells: [{row: 0, col: 0, value: {kind: "string", value: "Header"}}, {row: 1, col: 0, value: {kind: "number", value: 10}}],
    tables: [{id: 1, name: "NSS", hasHeaders: true, showTotals: false, showFilterButtons: false,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, columns: [{id: 1, name: "Header"}],
      style: {firstColumn: false, lastColumn: false, bandedRows: false, bandedColumns: false}}],
  }]};
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source));
  expect(imported.document.tables).toEqual({});
  expect(Object.values(imported.document.namedRanges).map(name => name.name)).toEqual(["Nß"]);
  expect(imported.document.results.cells["sheet-1"]).toHaveLength(2);
  expect(imported.document.results.cells["sheet-1"][1].data.value).toEqual({kind: "number", value: 10});
  expect(imported.warnings).toEqual([{code: "tables-and-filters", sheetName: "Data", message: 'Table "NSS" conflicts with another name at runtime or on export and was not imported.'}]);
});

it("keeps distinct XLSX sheet bindings when repairing a runtime case-fold collision", async () => {
  const base = workbook();
  const source: XlsxCoreWorkbookRecord = {...base, sheets: [
    {...base.sheets[0]!, name: "ß", cells: [{row: 0, col: 0, value: {kind: "number", value: 2}}]},
    {...base.sheets[0]!, name: "SS", cells: [{row: 0, col: 0, value: {kind: "number", value: 9}}]},
    {...base.sheets[0]!, name: "Refs", cells: [{row: 0, col: 0, formula: {kind: "ordinary", expression: "'ß'!A1+SS!A1"}, value: {kind: "number", value: 11}}]},
  ]};
  const imported = await parseRuntimeXlsxWorkbook(await writeXlsx(source));
  expect(imported.document.sheetOrder).toEqual(["sheet-1", "sheet-2", "sheet-3"]);
  expect(imported.document.sheets["sheet-3"].cells).toHaveLength(1);
  expect(imported.document.sheets["sheet-3"].cells[0].data.content).toEqual({kind: "formula", formula: "='ß'!A1+SS_1!A1"});
  expect(imported.document.results.cells["sheet-3"]).toHaveLength(1);
  expect(imported.document.results.cells["sheet-3"][0].data.value).toEqual({kind: "number", value: 11});
  const adapter = new RuntimeWorkbookXlsxAdapter({});
  const second = await adapter.import((await adapter.export(imported.document)).bytes);
  expect(second.document.sheetOrder).toHaveLength(3);
  expect(second.document.results.cells["sheet-3"]).toHaveLength(1);
  expect(second.document.results.cells["sheet-3"][0].data.value).toEqual({kind: "number", value: 11});
});
