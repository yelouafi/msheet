import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook, readXlsx, type XlsxCoreWorkbookRecord} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";

const relNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

function compatibilityPackage(names = ["PivotTable1", "PivotTable1"]) {
  const workbook: XlsxCoreWorkbookRecord = {
    dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    pivotCaches: [{cacheId: 1, refreshOnLoad: false,
      source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}},
      fields: [{name: "Region", sharedItems: [{value: {kind: "string", value: "East"}}]}, {name: "Amount", sharedItems: []}],
      records: [[{kind: "string", value: "East"}, {kind: "number", value: 10}]],
    }],
    sheets: names.map((_, index) => ({
      name: index === 0 ? "My Sheet" : `Report ${index + 1}`, visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
      columns: [], rows: [], merges: [],
      cells: [
        {row: 0, col: 0, value: {kind: "string", value: "Region"}}, {row: 0, col: 1, value: {kind: "string", value: "Amount"}},
        {row: 1, col: 0, value: {kind: "string", value: "East"}}, {row: 1, col: 1, value: {kind: "number", value: 10}},
      ],
      hyperlinks: index === 0 ? [
        {range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, externalTarget: "https://example.com/internal"},
        {range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}, externalTarget: "https://example.com/external"},
      ] : [],
      pivotTables: [{name: `Original${index + 1}`, cacheId: 1, fieldCount: 2, dataFieldCount: 1,
        location: {start: {row: 0, col: 4}, end: {row: 2, col: 5}}, rowFieldIndexes: [0], columnFieldIndexes: [], reportFieldIndexes: [],
        filters: [], dataFields: [{name: "Total", fieldIndex: 1, aggregation: "sum", valueCalculation: "normal"}],
        grandTotalMode: "rowsAndColumns", subtotalFieldIndexes: [], reportLayout: "tabular", showItemsWithNoDataFieldIndexes: [], sort: [],
        style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false},
      }],
      charts: [{name: `Chart ${index + 1}`, type: "column", zIndex: 1,
        anchor: {row: 4, col: 4, offsetX: 0, offsetY: 0, width: 400, height: 300},
        pivotSource: {sheetIndex: index, pivotTableName: `Original${index + 1}`, formatId: 0},
        series: [{name: "Total", valuesSource: {sheetIndex: index, range: {start: {row: 1, col: 5}, end: {row: 1, col: 5}}}}],
        showTitle: false, showLegend: false, showCategoryAxis: true, showValueAxis: true, showGridlines: true,
      }],
    })),
  };
  const parts = new Map(encodeXlsxCoreWorkbook(workbook).parts);
  for (const [part, bytes] of parts) {
    if (!part.endsWith(".xml")) continue;
    let xml = new TextDecoder().decode(bytes);
    names.forEach((name, index) => {xml = xml.replaceAll(`Original${index + 1}`, name);});
    if (part === "xl/pivotCache/pivotCacheDefinition1.xml") xml = xml.replace('v="East"', 'v="Ea\u0002st"');
    parts.set(part, new TextEncoder().encode(xml));
  }
  const sheetRels = "xl/worksheets/_rels/sheet1.xml.rels";
  parts.set(sheetRels, new TextEncoder().encode(new TextDecoder().decode(parts.get(sheetRels))
    .replace('Target="https://example.com/internal" TargetMode="External"', 'Target="#&apos;My Sheet&apos;!A1"')
    .replace('https://example.com/external', 'C:\\My Files\\100%.xlsx')));
  const cacheRels = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels";
  const rels = parts.get(cacheRels);
  parts.set(cacheRels, new TextEncoder().encode((rels ? new TextDecoder().decode(rels) : `<Relationships xmlns="${packageRelNs}"></Relationships>`)
    .replace('</Relationships>', `<Relationship Type="${relNs}/externalLinkPath" TargetMode="External"/></Relationships>`)));
  return createOoxmlPackage(parts);
}

it("opens tolerant Excel parts, warns, binds same-named PivotCharts by sheet and exports a reloadable workbook", async () => {
  const bytes = await writeOoxmlArchive(compatibilityPackage());
  const decoded = await readXlsx(bytes);
  expect(decoded.workbook.sheets).toHaveLength(2);
  expect(decoded.workbook.sheets[0].hyperlinks).toEqual([
    {range: {start: {row: 1, col: 0}, end: {row: 1, col: 0}}, location: "'My Sheet'!A1"},
    {range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}, externalTarget: "C:\\My Files\\100%.xlsx"},
  ]);
  expect(decoded.workbook.pivotCaches).toHaveLength(1);
  expect(decoded.workbook.pivotCaches?.[0].fields[0].sharedItems).toEqual([{value: {kind: "string", value: "Ea\uFFFDst"}}]);
  const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([
    {code: "unsupported-content", sheetName: "My Sheet", message: 'Ignored a relationship in "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels" missing Id, Target.'},
    {code: "unsupported-content", sheetName: "My Sheet", message: 'Replaced 1 forbidden XML character(s) in "xl/pivotCache/pivotCacheDefinition1.xml" with U+FFFD; matching pivot items may be affected.'},
  ]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {
    const document = loaded.runtime.snapshot().document();
    expect(Object.values(document.pivotTables).map(p => [p.sheetId, p.name])).toEqual([["sheet-1", "PivotTable1"], ["sheet-2", "PivotTable1"]]);
    expect(Object.values(document.sheetObjects).map(o => [o.sheetId, o.kind === "chart" ? o.chart?.source : null])).toEqual([
      ["sheet-1", {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-1-1"}],
      ["sheet-2", {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-2-1"}],
    ]);
    const nativeReload = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, error => {throw error;});
    expect(nativeReload.status).toBe("loaded");
    if (nativeReload.status === "loaded") {
      expect(Object.values(nativeReload.runtime.snapshot().document().pivotTables).map(p => p.name)).toEqual(["PivotTable1", "PivotTable1"]);
      nativeReload.runtime.dispose();
    }
    const exported = await serializeRuntimeXlsxWorkbook(document);
    expect(exported.warnings).toEqual([]);
    const reimported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    expect(reimported.warnings).toEqual([]);
    expect(Object.values(reimported.document.pivotTables).map(p => [p.sheetId, p.name])).toEqual([["sheet-1", "PivotTable1"], ["sheet-2", "PivotTable1"]]);
    expect(Object.values(reimported.document.sheetObjects).map(o => o.kind === "chart" ? o.chart?.source : null)).toEqual([
      {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-1-1"},
      {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-2-1"},
    ]);
  } finally {loaded.runtime.dispose();}
});

it("binds unqualified same-named PivotCharts to their own worksheet", async () => {
  const parts = new Map(compatibilityPackage().parts);
  for (const part of ["xl/charts/chart1.xml", "xl/charts/chart2.xml"]) {
    const xml = new TextDecoder().decode(parts.get(part)).replace(/<c:name>[^<]+<\/c:name>/, "<c:name>PivotTable1</c:name>");
    parts.set(part, new TextEncoder().encode(xml));
  }
  const parsed = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.values(parsed.document.sheetObjects).map(o => o.kind === "chart" ? [o.sheetId, o.chart?.source] : null)).toEqual([
    ["sheet-1", {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-1-1"}],
    ["sheet-2", {kind: "pivotTableResult", orientation: "columns", pivotTableId: "xlsx-pivot-table-2-1"}],
  ]);
});

function replacePart(parts: Map<string, Uint8Array>, part: string, replace: (xml: string) => string) {
  parts.set(part, new TextEncoder().encode(replace(new TextDecoder().decode(parts.get(part)))));
}

it("imports optional PivotCache and PivotTable counts, including an invalid refresh-on-load cache", async () => {
  const parts = new Map(compatibilityPackage().parts);
  for (const part of ["xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotTables/pivotTable1.xml", "xl/pivotTables/pivotTable2.xml"]) {
    replacePart(parts, part, xml => xml.replace(/ count="[0-9]+"/g, "").replace('<pivotCacheDefinition ', '<pivotCacheDefinition invalid="1" ').replace('refreshOnLoad="0"', 'refreshOnLoad="1"'));
  }
  const parsed = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.values(parsed.document.pivotTables).map(p => p.name)).toEqual(["PivotTable1", "PivotTable1"]);
  const loaded = loadWorkbookRuntime(parsed.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});

it("skips an orphan unparseable PivotCache with a warning", async () => {
  const parts = new Map(compatibilityPackage().parts);
  replacePart(parts, "xl/workbook.xml", xml => xml.replace('</pivotCaches>', '<pivotCache cacheId="2" r:id="orphan"/></pivotCaches>'));
  replacePart(parts, "xl/_rels/workbook.xml.rels", xml => xml.replace('</Relationships>', `<Relationship Id="orphan" Type="${relNs}/pivotCacheDefinition" Target="pivotCache/orphan.xml"/></Relationships>`));
  replacePart(parts, "[Content_Types].xml", xml => xml.replace('</Types>', '<Override PartName="/xl/pivotCache/orphan.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/></Types>'));
  parts.set("xl/pivotCache/orphan.xml", new TextEncoder().encode('<broken'));
  // An abandoned PivotTable part is not a live worksheet report either.
  replacePart(parts, "[Content_Types].xml", xml => xml.replace('</Types>', '<Override PartName="/xl/pivotTables/orphan.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
  parts.set("xl/pivotTables/orphan.xml", new TextEncoder().encode("<abandoned/>"));
  parts.set("xl/pivotTables/_rels/orphan.xml.rels", new TextEncoder().encode(`<Relationships xmlns="${packageRelNs}"><Relationship Id="cache" Type="${relNs}/pivotCacheDefinition" Target="../pivotCache/orphan.xml"/></Relationships>`));
  const parsed = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.keys(parsed.document.pivotTables)).toHaveLength(2);
  expect(parsed.warnings.filter(w => w.message.includes("orphan"))).toEqual([
    {code: "pivot-tables", message: 'Skipped orphan PivotCache 2; no PivotTable references it.'},
  ]);
});

it("loads a same-sheet Pivot/Pivot-space pair with a deterministic per-sheet rename warning", async () => {
  const parts = new Map(compatibilityPackage(["Pivot", "Pivot "]).parts);
  replacePart(parts, "xl/worksheets/_rels/sheet1.xml.rels", xml => xml.replace('</Relationships>', `<Relationship Id="secondPivot" Type="${relNs}/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>`));
  replacePart(parts, "xl/worksheets/_rels/sheet2.xml.rels", xml => xml.replace(/<Relationship [^>]*Type="[^"]*\/pivotTable"[^>]*\/>/, ""));
  replacePart(parts, "xl/pivotTables/pivotTable2.xml", xml => xml.replace('ref="E1:F3"', 'ref="E8:F10"'));
  const parsed = await parseRuntimeXlsxWorkbook(await writeOoxmlArchive(createOoxmlPackage(parts)));
  expect(Object.values(parsed.document.pivotTables).map(p => [p.sheetId, p.name])).toEqual([["sheet-1", "Pivot"], ["sheet-1", "Pivot1"]]);
  expect(parsed.warnings.filter(w => w.message.includes("Renamed PivotTable"))).toEqual([
    {code: "pivot-tables", sheetName: "My Sheet", message: 'Renamed PivotTable "Pivot " to "Pivot1" on sheet "My Sheet" to keep names unique.'},
  ]);
  const loaded = loadWorkbookRuntime(parsed.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") loaded.runtime.dispose();
});
