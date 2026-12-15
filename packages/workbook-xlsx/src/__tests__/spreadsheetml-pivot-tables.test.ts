import {expectRuntimeAdapterParity} from "./fixtures/runtime-adapter-parity";
import {statePivotsToCore, type PreparedPivotExport} from "../xlsx-codec-pivots";
import {WarningBag} from "../xlsx-codec-shared";
import {readXlsx} from "@msheet/xlsx";
import {
  tokenizeXml,
  createOoxmlPackage,
  readOoxmlArchive,
  readOoxmlPackageGraph,
  writeOoxmlArchive,
  type OoxmlPackage,
} from "@msheet/ooxml";
import { describe, expect, it, afterEach } from "vitest";
import {
  parseXlsxWorkbook,
  serializeXlsxWorkbook,
} from "../index";
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook,
  type XlsxCoreWorkbookRecord,
} from "@msheet/xlsx";
import {loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "../runtime";
const runtimes: Extract<ReturnType<typeof loadWorkbookRuntime>, {status: "loaded"}>["runtime"][] = [];
async function loadFixture(bytes: Uint8Array) {
  const imported = await parseRuntimeXlsxWorkbook(bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  runtimes.push(loaded.runtime); return loaded.runtime;
}
async function commit(runtime: typeof runtimes[number], command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
}

const encoder = new TextEncoder();
const decoder = new TextDecoder();
const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

async function expectFourFieldCacheTypes(bytes: Uint8Array) {
  const pkg = await readOoxmlArchive(bytes);
  const caches = [...pkg.parts].filter(([name]) => /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(name));
  expect(caches).toHaveLength(1);
  const attrs = [...tokenizeXml(caches[0]![1])].flatMap(t => t.type === "start-element" && t.name.localName === "sharedItems"
    ? [Object.fromEntries(t.attributes.map(a => [a.name.localName, a.value]))] : []);
  expect(attrs).toEqual([{count: "2"}, {count: "2"}, {count: "2"},
    {count: "4", containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1"}]);
}

function replaceXml(
  parts: Map<string, Uint8Array>,
  partName: string,
  mutate: (xml: string) => string,
): void {
  const bytes = parts.get(partName);
  if (!bytes) throw new Error(`Missing test fixture part ${partName}.`);
  parts.set(partName, encoder.encode(mutate(decoder.decode(bytes))));
}

function pivotPackage(options: {
  tableSource?: boolean;
  aggregation?: string;
} = {}): OoxmlPackage {
  const source: XlsxCoreWorkbookRecord = {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    styles: [{}],
    sheets: [{
      name: "Data",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [
        { row: 0, col: 0, value: { kind: "string", value: "Region" } },
        { row: 0, col: 1, value: { kind: "string", value: "Quarter" } },
        { row: 0, col: 2, value: { kind: "string", value: "Channel" } },
        { row: 0, col: 3, value: { kind: "string", value: "Sales" } },
        { row: 1, col: 0, value: { kind: "string", value: "East" } },
        { row: 1, col: 1, value: { kind: "string", value: "Q1" } },
        { row: 1, col: 2, value: { kind: "string", value: "Online" } },
        { row: 1, col: 3, value: { kind: "number", value: 10 } },
        { row: 2, col: 0, value: { kind: "string", value: "East" } },
        { row: 2, col: 1, value: { kind: "string", value: "Q2" } },
        { row: 2, col: 2, value: { kind: "string", value: "Retail" } },
        { row: 2, col: 3, value: { kind: "number", value: 20 } },
        { row: 3, col: 0, value: { kind: "string", value: "West" } },
        { row: 3, col: 1, value: { kind: "string", value: "Q1" } },
        { row: 3, col: 2, value: { kind: "string", value: "Online" } },
        { row: 3, col: 3, value: { kind: "number", value: 30 } },
        { row: 4, col: 0, value: { kind: "string", value: "West" } },
        { row: 4, col: 1, value: { kind: "string", value: "Q2" } },
        { row: 4, col: 2, value: { kind: "string", value: "Retail" } },
        { row: 4, col: 3, value: { kind: "number", value: 40 } },
      ],
      merges: [],
      ...(options.tableSource
        ? {
            tables: [{
              id: 1,
              name: "SalesData",
              range: { start: { row: 0, col: 0 }, end: { row: 4, col: 3 } },
              hasHeaders: true,
              showTotals: false,
              showFilterButtons: true,
              columns: ["Region", "Quarter", "Channel", "Sales"].map((name, index) => ({
                id: index + 1,
                name,
              })),
              style: {
                bandedRows: true,
                bandedColumns: false,
                firstColumn: false,
                lastColumn: false,
              },
            }],
          }
        : {}),
    }, {
      name: "Pivot",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [{ row: 2, col: 4, value: { kind: "string", value: "STALE CACHE OUTPUT" } }],
      merges: [{ start: { row: 2, col: 4 }, end: { row: 2, col: 5 } }],
    }],
  };
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  replaceXml(parts, "[Content_Types].xml", (xml) => xml.replace(
    "</Types>",
    `<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>`,
  ));
  replaceXml(parts, "xl/workbook.xml", (xml) => xml
    .replace(
      "</workbook>",
      `<pivotCaches><pivotCache cacheId="1" r:id="rIdPivotCache1"/></pivotCaches></workbook>`,
    ));
  replaceXml(parts, "xl/_rels/workbook.xml.rels", (xml) => xml.replace(
    "</Relationships>",
    `<Relationship Id="rIdPivotCache1" Type="${REL_NS}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
  ));
  parts.set("xl/worksheets/_rels/sheet2.xml.rels", encoder.encode(
    `<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdPivot1" Type="${REL_NS}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotTables/_rels/pivotTable1.xml.rels", encoder.encode(
    `<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdCache" Type="${REL_NS}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", encoder.encode(
    `<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdRecords" Type="${REL_NS}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/pivotCacheDefinition1.xml", encoder.encode(
    `<pivotCacheDefinition xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" r:id="rIdRecords" recordCount="4" refreshOnLoad="1"><cacheSource type="worksheet"><worksheetSource ${options.tableSource ? 'name="SalesData"' : 'ref="A1:D5" sheet="Data"'}/></cacheSource><cacheFields count="4"><cacheField name="Region"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="Quarter"><sharedItems count="2"><s v="Q1"/><s v="Q2"/></sharedItems></cacheField><cacheField name="Channel"><sharedItems count="2"><s v="Online"/><s v="Retail"/></sharedItems></cacheField><cacheField name="Sales"><sharedItems count="0"/></cacheField></cacheFields></pivotCacheDefinition>`,
  ));
  parts.set("xl/pivotCache/pivotCacheRecords1.xml", encoder.encode(
    `<pivotCacheRecords xmlns="${MAIN_NS}" count="4"><r><x v="0"/><x v="0"/><x v="0"/><n v="10"/></r><r><x v="0"/><x v="1"/><x v="1"/><n v="20"/></r><r><x v="1"/><x v="0"/><x v="0"/><n v="30"/></r><r><x v="1"/><x v="1"/><x v="1"/><n v="40"/></r></pivotCacheRecords>`,
  ));
  // Reader-tolerance input: subtotal=0 with a default item is intentionally
  // inconsistent. This legacy input is not an oracle for writer output.
  parts.set("xl/pivotTables/pivotTable1.xml", encoder.encode(
    `<pivotTableDefinition xmlns="${MAIN_NS}" name="Sales Pivot" cacheId="1" compact="0" outline="0" rowGrandTotals="1" colGrandTotals="1"><location ref="E3:H7"/><pivotFields count="4"><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisCol" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisPage" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" defaultSubtotal="0" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><colFields count="1"><field x="1"/></colFields><pageFields count="1"><pageField fld="2" item="0"/></pageFields><dataFields count="1"><dataField name="Sum of Sales" fld="3" subtotal="${options.aggregation ?? "sum"}" showDataAs="normal" numFmtId="4"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0"/></pivotTableDefinition>`,
  ));
  return createOoxmlPackage(parts);
}

describe("SpreadsheetML PivotTables", () => {
  afterEach(() => {for (const runtime of runtimes.splice(0)) runtime.dispose();});
  it("imports durable PivotTable definitions over worksheet data", async () => {
    const pkg = pivotPackage();

    const parsed = await parseXlsxWorkbook(await writeOoxmlArchive(pkg));
    expect(parsed.state.pivotSources?.["xlsx-pivot-source-1"]).toMatchObject({
      kind: "range",
      sheetId: "sheet-1",
      fieldIds: [
        "xlsx-pivot-source-1:field:1",
        "xlsx-pivot-source-1:field:2",
        "xlsx-pivot-source-1:field:3",
        "xlsx-pivot-source-1:field:4",
      ],
    });
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]).toMatchObject({
      name: "Sales Pivot",
      sourceId: "xlsx-pivot-source-1",
      sheetId: "sheet-2",
      anchor: { row: 2, col: 4 },
      definition: {
        schemaVersion: 6,
        rowFieldIds: ["xlsx-pivot-source-1:field:1"],
        columnFieldIds: ["xlsx-pivot-source-1:field:2"],
        filters: [{ kind: "items", fieldId: "xlsx-pivot-source-1:field:3", items: ["Online"] }],
        measures: [{ summarizeBy: "sum", displayFormat: "#,##0.00" }],
        reportLayout: "tabular",
      },
    });
    expect(parsed.state.sheets["sheet-2"]?.cells["2,4"]).toBeUndefined();
    expect(parsed.state.sheets["sheet-2"]?.merges).toEqual({});

    const runtime = await loadFixture(await writeOoxmlArchive(pkg));
    expect(runtime.snapshot().pivotReports().find(pivot => pivot.name === "Sales Pivot")?.range?.start)
      .toEqual({row: 2, col: 4});
  });

  it("exports deterministic PivotTable/cache parts and reimports the durable report", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const serialized = await serializeXlsxWorkbook(imported.state);
    await expectFourFieldCacheTypes(serialized.bytes);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const graph = readOoxmlPackageGraph(pkg);
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(serialized.warnings).toEqual([]);
    expect(pkg.parts.has("xl/pivotCache/pivotCacheDefinition1.xml")).toBe(true);
    expect(pkg.parts.has("xl/pivotCache/pivotCacheRecords1.xml")).toBe(true);
    expect(pkg.parts.has("xl/pivotTables/pivotTable1.xml")).toBe(true);
    expect(graph.relationshipsBySource.get("xl/worksheets/sheet2.xml")?.relationships
      .some((relationship) => relationship.type.endsWith("/pivotTable"))).toBe(true);
    expect(graph.relationshipsBySource.get("xl/pivotTables/pivotTable1.xml")?.relationships)
      .toEqual([expect.objectContaining({
        targetMode: "internal",
        resolvedTarget: { partName: "xl/pivotCache/pivotCacheDefinition1.xml", fragment: null },
      })]);
    expect(decoded.workbook.pivotCaches?.[0]).toMatchObject({
      cacheId: 1,
      source: { kind: "range", sheetIndex: 0 },
      refreshOnLoad: true,
    });
    expect(decoded.workbook.sheets[1]?.pivotTables?.[0]).toMatchObject({
      name: "Sales Pivot",
      rowFieldIndexes: [0],
      columnFieldIndexes: [1],
      dataFields: [{ aggregation: "sum", displayFormat: "#,##0.00" }],
    });
    expect(decoded.workbook.sheets[1]?.cells.some((cell) => (
      cell.row >= 2 && cell.col >= 4 && cell.value !== undefined
    ))).toBe(true);

    const reimported = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:228", serialized.bytes);
    expect(reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]).toMatchObject({
      name: "Sales Pivot",
      sourceId: "xlsx-pivot-source-1",
      definition: {
        rowFieldIds: ["xlsx-pivot-source-1:field:1"],
        columnFieldIds: ["xlsx-pivot-source-1:field:2"],
        filters: [{ kind: "items", items: ["Online"] }],
        measures: [{ summarizeBy: "sum", displayFormat: "#,##0.00" }],
      },
    });
  });

  it("round-trips a native PivotChart binding without trusting chart formulas", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.sheetObjects = {
      "pivot-chart": {
        id: "pivot-chart",
        kind: "chart",
        name: "Sales PivotChart",
        sheetId: "sheet-2",
        anchor: {
          cell: { row: 2, col: 9 },
          offsetX: 0,
          offsetY: 0,
          width: 520,
          height: 340,
        },
        zIndex: 1,
        chart: {
          type: "column",
          pivotChart: true,
          source: {
            kind: "pivotTableResult",
            orientation: "columns",
            pivotTableId: pivotTable.id,
          },
          title: "Sales by region",
        },
      },
    };

    const serialized = await serializeXlsxWorkbook(imported.state);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:274", serialized.bytes);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const chartXml = decoder.decode(pkg.parts.get("xl/charts/chart1.xml"));
    expect(serialized.warnings).toEqual([]);
    expect(chartXml).toContain(
      "<c:pivotSource><c:name>[0]Pivot!Sales Pivot</c:name><c:fmtId val=\"0\"/></c:pivotSource>",
    );
    expect(chartXml).toContain("<c:cat><c:strRef>");
    expect(chartXml).toContain("<c:val><c:numRef>");
    expect(decodeXlsxCoreWorkbook(pkg).workbook.sheets[1]?.charts?.[0])
      .toMatchObject({
        pivotSource: {
          sheetIndex: 1,
          pivotTableName: "Sales Pivot",
          formatId: 0,
        },
      });

    const malformedParts = new Map(pkg.parts);
    replaceXml(malformedParts, "xl/charts/chart1.xml", (xml) => (
      xml.replace('<c:fmtId val="0"/>', "")
    ));
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(malformedParts)))
      .toThrowError(/PivotChart source is missing its format identifier/i);

    const staleParts = new Map(pkg.parts);
    replaceXml(staleParts, "xl/charts/chart1.xml", (xml) => (
      xml.replace(/'Pivot'!/g, "'Data'!")
    ));
    const reimported = await parseXlsxWorkbook(
      await writeOoxmlArchive(createOoxmlPackage(staleParts)),
    );
    expect(reimported.warnings).toEqual([]);
    expect(reimported.state.sheetObjects?.["xlsx-chart-2-1"]?.chart).toMatchObject({
      pivotChart: true,
      source: {
        kind: "pivotTableResult",
        orientation: "columns",
        pivotTableId: "xlsx-pivot-table-2-1",
      },
    });
    expect(reimported.state.sheetObjects?.["xlsx-chart-2-1"]?.chart?.series)
      .toEqual([expect.not.objectContaining({ valuesSource: expect.anything() })]);
  });

  it("exports filtered PivotChart presentation by semantic series identity", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const runtime = await loadFixture(await serializeXlsxWorkbook(imported.state).then(result => result.bytes));
    const pivotTable = runtime.snapshot().document().pivotTables["xlsx-pivot-table-2-1"];
    await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId: pivotTable.id,
      definition: {...pivotTable.definition, filters: []}}]});
    await commit(runtime, {kind: "chart.create", definition: {sheetId: pivotTable.sheetId, name: "PivotChart 1", zIndex: 0,
      anchor: {cell: {row: 2, col: 9}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {pivotChart: true, showTitle: true, title: pivotTable.name, source: {kind: "pivotTableResult", pivotTableId: pivotTable.id, orientation: "columns"}}}});
    const chart = runtime.snapshot().object("object-1")!;
    const initial = runtime.snapshot().chartData(chart.id);
    const q1 = initial?.series.find((series) => series.name === "Q1");
    const q2 = initial?.series.find((series) => series.name === "Q2");
    if (!q1?.semanticKey || !q2?.semanticKey) {
      throw new Error("Expected semantic PivotChart series identities.");
    }
    const {id: _id, kind: _kind, ...ownedDefinition} = chart;
    const chartDefinition: ChartDefinition = JSON.parse(JSON.stringify(ownedDefinition));
    await commit(runtime, {kind: "chart.update", objectId: chart.id, definition: {...chartDefinition, chart: {...chartDefinition.chart,
      series: [{
        name: "Q1 override",
        semanticKey: q1.semanticKey,
        sourceIndex: q1.sourceIndex,
      }, {
        color: "#222222",
        name: "Q2 override",
        semanticKey: q2.semanticKey,
        sourceIndex: q2.sourceIndex,
      }],
    }}});
    const sourceSheetId = runtime.snapshot().document().sheetOrder[0];
    await commit(runtime, {kind: "cells.write", sheetId: sourceSheetId, writes: [{row: 1, col: 1, input: "Q2"}, {row: 3, col: 1, input: "Q2"}]});
    await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotTable.id]});
    expect(runtime.snapshot().chartData(chart.id)?.series).toMatchObject([{
      color: "#222222",
      name: "Q2 override",
      semanticKey: q2.semanticKey,
    }]);

    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:371", serialized.bytes);
    const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(serialized.bytes));
    expect(serialized.warnings).toEqual([]);
    expect(decoded.workbook.sheets[1]?.charts?.[0]?.series).toMatchObject([{
      name: "Q2 override",
      style: { fill: { color: "#222222" } },
    }]);
  });

  it("skips a PivotChart whose named PivotTable cannot be resolved", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    imported.state.sheetObjects = {
      "pivot-chart": {
        id: "pivot-chart",
        kind: "chart",
        name: "Sales PivotChart",
        sheetId: "sheet-2",
        anchor: {
          cell: { row: 2, col: 9 },
          offsetX: 0,
          offsetY: 0,
          width: 520,
          height: 340,
        },
        zIndex: 1,
        chart: {
          pivotChart: true,
          source: {
            kind: "pivotTableResult",
            orientation: "columns",
            pivotTableId: "xlsx-pivot-table-2-1",
          },
        },
      },
    };
    const pkg = await readOoxmlArchive(
      (await serializeXlsxWorkbook(imported.state)).bytes,
    );
    const unresolvedParts = new Map(pkg.parts);
    replaceXml(unresolvedParts, "xl/charts/chart1.xml", (xml) => (
      xml.replace("[0]Pivot!Sales Pivot", "Missing Pivot")
    ));

    const parsed = await parseXlsxWorkbook(
      await writeOoxmlArchive(createOoxmlPackage(unresolvedParts)),
    );
    expect(parsed.state.sheetObjects).toEqual({});
    expect(parsed.warnings).toContainEqual(expect.objectContaining({
      code: "charts",
      sheetName: "Pivot",
    }));
  });

  it("binds a named worksheet-table PivotCache to the imported durable table", async () => {
    const parsed = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage({ tableSource: true })),
    );
    expect(parsed.state.pivotSources?.["xlsx-pivot-source-1"]).toEqual({
      id: "xlsx-pivot-source-1",
      kind: "table",
      revision: 1,
      refreshPolicy: "manual",
      tableId: "xlsx-table-1-1",
    });
    expect(parsed.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition.rowFieldIds)
      .toEqual(["column_1"]);
    const exported = await serializeXlsxWorkbook(parsed.state);
    await expectFourFieldCacheTypes(exported.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:440", exported.bytes);
    const reimported = await parseXlsxWorkbook(exported.bytes);
    expect(reimported.state.pivotSources?.["xlsx-pivot-source-1"]).toMatchObject({
      kind: "table",
      tableId: "xlsx-table-1-1",
    });
  });

  it("exports one shared PivotCache for multiple deterministic PivotTable parts", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const original = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.pivotTables!["pivot-copy"] = {
      ...original,
      id: "pivot-copy",
      name: "Sales Pivot Copy",
      anchor: { row: 10, col: 4 },
    };
    const first = await serializeXlsxWorkbook(imported.state);
    await expectFourFieldCacheTypes(first.bytes);
    const second = await serializeXlsxWorkbook(imported.state);
    expect(first.bytes).toEqual(second.bytes);
    const pkg = await readOoxmlArchive(first.bytes);
    expect([...pkg.parts.keys()].filter((name) => name.includes("pivotCacheDefinition")))
      .toEqual([
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels",
        "xl/pivotCache/pivotCacheDefinition1.xml",
      ]);
    expect([...pkg.parts.keys()].filter((name) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(name)))
      .toEqual(["xl/pivotTables/pivotTable1.xml", "xl/pivotTables/pivotTable2.xml"]);

    const reimported = await parseXlsxWorkbook(first.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:472", first.bytes);
    expect(Object.keys(reimported.state.pivotSources ?? {})).toHaveLength(1);
    expect(Object.values(reimported.state.pivotTables ?? {}).map((pivotTable) => (
      [pivotTable.name, pivotTable.sourceId]
    ))).toEqual([
      ["Sales Pivot", "xlsx-pivot-source-1"],
      ["Sales Pivot Copy", "xlsx-pivot-source-1"],
    ]);
  });

  it("uses separate PivotCaches for incompatible grouping shapes over one source", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const original = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.pivotTables!["pivot-grouped-copy"] = {
      ...original,
      id: "pivot-grouped-copy",
      name: "Grouped Copy",
      anchor: { row: 10, col: 4 },
      definition: {
        ...original.definition,
        columnFieldIds: [],
        manualGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:1",
          fieldName: "Region Groups",
          groups: [{
            id: "all-regions",
            name: "All Regions",
            items: ["East", "West"],
          }],
        }],
      },
    };

    const exported = await serializeXlsxWorkbook(imported.state);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:508", exported.bytes);
    const pkg = await readOoxmlArchive(exported.bytes);
    expect([...pkg.parts.keys()].filter((name) => (
      /^xl\/pivotCache\/pivotCacheDefinition\d+\.xml$/.test(name)
    ))).toEqual([
      "xl/pivotCache/pivotCacheDefinition1.xml",
      "xl/pivotCache/pivotCacheDefinition2.xml",
    ]);
    const prepared = statePivotsToCore(imported.state, new WarningBag()).preparedById;
    const captures = new Map([...prepared].map(([id, report]) => [id, {source: report.resolvedSource, definition: report.pivotTable.definition,
      result: report.result, layout: report.layout, locale: "en-US"}]));
    const retained = await serializeXlsxWorkbook(imported.state, captures);
    expect((await readXlsx(retained.bytes)).workbook.pivotCaches).toHaveLength(2);
  });

  it("round-trips multiple measures and axis-item filters", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        filters: [
          ...pivotTable.definition.filters,
          {
            id: "exclude-west",
            kind: "axisItems",
            fieldId: "xlsx-pivot-source-1:field:1",
            mode: "exclude",
            items: ["West"],
          },
        ],
        measures: [
          ...pivotTable.definition.measures,
          {
            id: "count-sales",
            sourceFieldId: "xlsx-pivot-source-1:field:4",
            caption: "Count of Sales",
            summarizeBy: "count",
            valueCalculation: { kind: "normal" },
          },
        ],
      },
    };
    const exported = await serializeXlsxWorkbook(imported.state);
    await expectFourFieldCacheTypes(exported.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:555", exported.bytes);
    const reimported = await parseXlsxWorkbook(exported.bytes);
    const definition = reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition;
    expect(definition?.measures.map((measure) => [measure.caption, measure.summarizeBy]))
      .toEqual([["Sum of Sales", "sum"], ["Count of Sales", "count"]]);
    expect(definition?.filters).toEqual(expect.arrayContaining([
      expect.objectContaining({ kind: "axisItems", mode: "exclude", items: ["West"] }),
    ]));
  });

  it("preserves an unfiltered field in the PivotTable report-filter area", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    const reportFilter = pivotTable.definition.filters[0]!;
    if (reportFilter.kind !== "items") throw new Error("Expected a report item filter.");
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        filters: [{
          ...reportFilter,
          mode: "exclude",
          items: [],
        }],
      },
    };
    const exported = await serializeXlsxWorkbook(imported.state);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:584", exported.bytes);
    const reimported = await parseXlsxWorkbook(exported.bytes);
    expect(reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition.filters)
      .toEqual([expect.objectContaining({ kind: "items", mode: "exclude", items: [] })]);
  });

  it("round-trips advanced label, value, rank filters and value sorting", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    const measureId = pivotTable.definition.measures[0]!.id;
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        filters: [{
          id: "label-filter",
          kind: "label",
          fieldId: "xlsx-pivot-source-1:field:1",
          operator: "contains",
          value: "eas*",
        }, {
          id: "value-filter",
          kind: "value",
          fieldId: "xlsx-pivot-source-1:field:2",
          measureId,
          operator: "between",
          value: { kind: "number", value: 10 },
          secondValue: { kind: "number", value: 40 },
        }, {
          id: "rank-filter",
          kind: "rank",
          fieldId: "xlsx-pivot-source-1:field:1",
          measureId,
          direction: "bottom",
          count: 2,
        }],
        sort: [{
          fieldId: "xlsx-pivot-source-1:field:2",
          direction: "descending",
          by: { kind: "value", measureId },
        }],
      },
    };

    const serialized = await serializeXlsxWorkbook(imported.state);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const pivotXml = decoder.decode(pkg.parts.get("xl/pivotTables/pivotTable1.xml"));
    expect(serialized.warnings).toEqual([]);
    expect(pivotXml).toMatch(/<filter(?=[^>]*fld="0")(?=[^>]*type="captionContains")(?=[^>]*id="1")(?=[^>]*stringValue1="eas\*")[^>]*>/);
    expect(pivotXml).toContain('val="*eas~**"');
    expect(pivotXml).toMatch(/<filter(?=[^>]*fld="1")(?=[^>]*type="valueBetween")(?=[^>]*id="2")(?=[^>]*iMeasureFld="0")[^>]*>/);
    expect(pivotXml).toContain('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="10"/><customFilter operator="lessThanOrEqual" val="40"/></customFilters>');
    expect(pivotXml).toMatch(/<filter(?=[^>]*fld="0")(?=[^>]*type="count")(?=[^>]*id="3")(?=[^>]*iMeasureFld="0")[^>]*>/);
    expect(pivotXml).toMatch(/<top10(?=[^>]*top="0")(?=[^>]*percent="0")(?=[^>]*val="2")[^>]*\/>/);
    expect(pivotXml).toContain("<autoSortScope>");
    expect(pivotXml).toMatch(/<reference(?=[^>]*field="4294967294")(?=[^>]*count="1")(?=[^>]*selected="0")[^>]*><x v="0"\/><\/reference>/);

    const decoded = decodeXlsxCoreWorkbook(pkg);
    expect(decoded.workbook.sheets[1]?.pivotTables?.[0]).toMatchObject({
      filters: [{
        kind: "label",
        fieldIndex: 0,
        operator: "contains",
        value: "eas*",
      }, {
        kind: "value",
        fieldIndex: 1,
        measureIndex: 0,
        operator: "between",
        value: 10,
        secondValue: 40,
      }, {
        kind: "rank",
        fieldIndex: 0,
        measureIndex: 0,
        direction: "bottom",
        count: 2,
      }],
      sort: [{
        fieldIndex: 1,
        direction: "descending",
        by: { kind: "value", measureIndex: 0 },
      }],
    });

    const reimported = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:672", serialized.bytes);
    const definition = reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition;
    expect(definition?.filters).toMatchObject([{
      kind: "label",
      fieldId: "xlsx-pivot-source-1:field:1",
      operator: "contains",
      value: "eas*",
    }, {
      kind: "value",
      fieldId: "xlsx-pivot-source-1:field:2",
      measureId: "xlsx-pivot-table-2-1:measure:1",
      operator: "between",
      value: { kind: "number", value: 10 },
      secondValue: { kind: "number", value: 40 },
    }, {
      kind: "rank",
      fieldId: "xlsx-pivot-source-1:field:1",
      measureId: "xlsx-pivot-table-2-1:measure:1",
      direction: "bottom",
      count: 2,
    }]);
    expect(definition?.sort).toEqual([{
      fieldId: "xlsx-pivot-source-1:field:2",
      direction: "descending",
      by: { kind: "value", measureId: "xlsx-pivot-table-2-1:measure:1" },
    }]);
  });

  it("round-trips numeric interval grouping through a generated cache field", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        rowFieldIds: ["xlsx-pivot-source-1:field:4"],
        columnFieldIds: [],
        numericGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:4",
          start: { kind: "number", value: 10 },
          end: { kind: "number", value: 40 },
          step: { kind: "number", value: 10 },
        }],
      },
    };

    const serialized = await serializeXlsxWorkbook(imported.state);
    const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(serialized.bytes));
    expect(serialized.warnings).toEqual([]);
    expect(decoded.workbook.pivotCaches?.[0]?.fields).toHaveLength(5);
    expect(decoded.workbook.pivotCaches?.[0]?.fields[4]).toMatchObject({
      name: "Sales Groups",
      databaseField: false,
      grouping: {
        baseFieldIndex: 3,
        range: { groupBy: "range", startNumber: 10, endNumber: 40, interval: 10 },
      },
    });
    const reimported = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:733", serialized.bytes);
    expect(reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition)
      .toMatchObject({
        rowFieldIds: ["xlsx-pivot-source-1:field:4"],
        numericGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:4",
          start: { kind: "number", value: 10 },
          end: { kind: "number", value: 40 },
          step: { kind: "number", value: 10 },
        }],
      });
  });

  it("round-trips year and quarter date grouping through native range properties", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const runtime = await loadFixture(await serializeXlsxWorkbook(imported.state).then(result => result.bytes));
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes:
      ["2025-01-15", "2025-04-15", "2026-01-15", "2026-04-15"].map((input, row) => ({row: row + 1, col: 1, input}))});
    const pivotTable = runtime.snapshot().document().pivotTables["xlsx-pivot-table-2-1"];
    await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotTable.id]});
    await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId: pivotTable.id, definition: {
      ...pivotTable.definition, rowFieldIds: ["xlsx-pivot-source-1:field:2"], columnFieldIds: [],
      dateGroupings: [{fieldId: "xlsx-pivot-source-1:field:2", levels: ["year", "quarter"]}],
    }}]});
    const serialized = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
    const decoded = decodeXlsxCoreWorkbook(await readOoxmlArchive(serialized.bytes));
    expect(serialized.warnings).toEqual([]);
    expect(decoded.workbook.pivotCaches?.[0]?.fields.slice(4)).toMatchObject([
      {
        name: "Years",
        databaseField: false,
        grouping: { baseFieldIndex: 1, range: { groupBy: "years" } },
      },
      {
        name: "Quarters",
        databaseField: false,
        grouping: { baseFieldIndex: 1, range: { groupBy: "quarters" } },
      },
    ]);
    const reimported = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:788", serialized.bytes);
    expect(reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition)
      .toMatchObject({
        rowFieldIds: ["xlsx-pivot-source-1:field:2"],
        dateGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:2",
          levels: ["year", "quarter"],
        }],
      });
  });

  it("round-trips manual groups and rejects a truncated discrete mapping", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    const measureId = pivotTable.definition.measures[0]!.id;
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        columnFieldIds: [],
        manualGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:1",
          fieldName: "Region Groups",
          groups: [{
            id: "all-regions",
            name: "All Regions",
            items: ["East", "West"],
          }],
        }],
        filters: [
          ...pivotTable.definition.filters,
          {
            id: "group-label-filter",
            kind: "label",
            fieldId: "xlsx-pivot-source-1:field:1",
            operator: "contains",
            value: "All",
          },
        ],
        sort: [{
          fieldId: "xlsx-pivot-source-1:field:1",
          direction: "descending",
          by: { kind: "value", measureId },
        }],
      },
    };

    const serialized = await serializeXlsxWorkbook(imported.state);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    expect(serialized.warnings).toEqual([]);
    expect(decoded.workbook.pivotCaches?.[0]?.fields[4]).toMatchObject({
      name: "Region Groups",
      databaseField: false,
      grouping: {
        baseFieldIndex: 0,
        discreteItemIndexes: [0, 0],
        groupItems: [{ value: { kind: "string", value: "All Regions" } }],
      },
    });
    const reimported = await parseXlsxWorkbook(serialized.bytes);
    await expectRuntimeAdapterParity("spreadsheetml-pivot-tables.test:851", serialized.bytes);
    expect(reimported.state.pivotTables?.["xlsx-pivot-table-2-1"]?.definition)
      .toMatchObject({
        rowFieldIds: ["xlsx-pivot-source-1:field:1"],
        manualGroupings: [{
          fieldId: "xlsx-pivot-source-1:field:1",
          fieldName: "Region Groups",
          groups: [{ name: "All Regions", items: ["East", "West"] }],
        }],
        filters: expect.arrayContaining([expect.objectContaining({
          kind: "label",
          fieldId: "xlsx-pivot-source-1:field:1",
          operator: "contains",
          value: "All",
        })]),
        sort: [{
          fieldId: "xlsx-pivot-source-1:field:1",
          direction: "descending",
          by: {
            kind: "value",
            measureId: "xlsx-pivot-table-2-1:measure:1",
          },
        }],
      });

    const malformedParts = new Map(pkg.parts);
    replaceXml(malformedParts, "xl/pivotCache/pivotCacheDefinition1.xml", (xml) => (
      xml.replace('<discretePr count="2">', '<discretePr count="1">')
    ));
    await expect(parseXlsxWorkbook(
      await writeOoxmlArchive(createOoxmlPackage(malformedParts)),
    ))
      .rejects.toThrowError(/discrete-grouping count/i);
  });

  it("safely flattens unsupported filter types", async () => {
    const unsupportedParts = new Map(pivotPackage().parts);
    replaceXml(unsupportedParts, "xl/pivotTables/pivotTable1.xml", (xml) => xml.replace(
      "</pivotTableDefinition>",
      '<filters count="1"><filter fld="0" type="percent" id="1" iMeasureFld="0"/></filters></pivotTableDefinition>',
    ));
    const parsed = await parseXlsxWorkbook(
      await writeOoxmlArchive(createOoxmlPackage(unsupportedParts)),
    );
    expect(parsed.state.pivotTables).toEqual({});
    expect(parsed.state.sheets["sheet-2"]?.cells["2,4"]?.value).toBe("STALE CACHE OUTPUT");
    expect(parsed.warnings).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "pivot-tables", sheetName: "Pivot" }),
    ]));
  });

  it("keeps materialized output when a PivotTable measure is unsupported", async () => {
    const parsed = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage({ aggregation: "product" })),
    );
    expect(parsed.state.pivotSources).toEqual({});
    expect(parsed.state.pivotTables).toEqual({});
    expect(parsed.state.sheets["sheet-2"]?.cells["2,4"]?.value).toBe("STALE CACHE OUTPUT");
    expect(parsed.warnings).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "pivot-tables", sheetName: "Pivot" }),
    ]));
  });

  it("flattens unsupported durable PivotTable semantics without emitting partial parts", async () => {
    const imported = await parseXlsxWorkbook(
      await writeOoxmlArchive(pivotPackage()),
    );
    const pivotTable = imported.state.pivotTables?.["xlsx-pivot-table-2-1"]!;
    imported.state.pivotTables![pivotTable.id] = {
      ...pivotTable,
      definition: {
        ...pivotTable.definition,
        collapsedRowMemberIds: ["unsupported-collapsed-member"],
      },
    };

    const serialized = await serializeXlsxWorkbook(imported.state);
    const pkg = await readOoxmlArchive(serialized.bytes);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    expect(serialized.warnings).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "pivot-tables", sheetName: "Pivot" }),
    ]));
    expect(pkg.parts.has("xl/pivotTables/pivotTable1.xml")).toBe(false);
    expect(pkg.parts.has("xl/pivotCache/pivotCacheDefinition1.xml")).toBe(false);
    expect(decoded.workbook.sheets[1]?.pivotTables).toBeUndefined();
    expect(decoded.workbook.sheets[1]?.cells.some((cell) => (
      cell.row >= 2 && cell.col >= 4 && cell.value !== undefined
    ))).toBe(true);
  });
});


it("prepares XLSX Pivot export without changing authored owners or using saved result revisions", async () => {
  const imported = await parseXlsxWorkbook(await writeOoxmlArchive(pivotPackage()));
  const before = structuredClone(imported.document);
  const first = await serializeXlsxWorkbook(imported.document);
  expect(imported.document).toEqual(before);
  const pivot = Object.values(imported.document.pivotTables!)[0];
  pivot.resultRevision += 100;
  const second = await serializeXlsxWorkbook(imported.document);
  expect((await parseXlsxWorkbook(second.bytes)).document).toEqual((await parseXlsxWorkbook(first.bytes)).document);
  expect(second.warnings).toEqual(first.warnings);
  Object.assign(pivot.definition, {schemaVersion: 5});
  await expect(serializeXlsxWorkbook(imported.document)).rejects.toThrow("Unsupported persisted PivotDefinition schema version");
});

it("shares equal retained caches across reports, revisions and record property order", async () => {
  const state = (await parseXlsxWorkbook(await writeOoxmlArchive(pivotPackage()))).document, id = "xlsx-pivot-table-2-1";
  state.pivotTables!["copy"] = {...state.pivotTables![id], id: "copy", name: "Unfiltered Copy", anchor: {row: 10, col: 4},
    definition: {...state.pivotTables![id].definition, filters: []}};
  const prepared = statePivotsToCore(state, new WarningBag()).preparedById;
  const capture = (report: PreparedPivotExport) => ({source: report.resolvedSource, definition: report.pivotTable.definition,
    result: report.result, layout: report.layout, locale: "en-US"});
  const first = capture(prepared.get(id)!), second = capture(prepared.get("copy")!);
  second.source = {...second.source, source: {...second.source.source, revision: second.source.source.revision + 1},
    records: second.source.records.map(record => Object.fromEntries(Object.entries(record).reverse()))};
  state.sheets["sheet-1"].cells["1,3"] = {input: "99", value: {kind: "number", value: 99}};
  const captures = new Map([[id, first], ["copy", second]]);
  const exported = await serializeXlsxWorkbook(state, captures);
  expect((await serializeXlsxWorkbook(state, captures)).bytes).toEqual(exported.bytes);
  const decoded = await readXlsx(exported.bytes);
  expect(decoded.workbook.pivotCaches).toHaveLength(1);
  expect(decoded.workbook.pivotCaches![0].refreshOnLoad).toBe(false);
  expect(decoded.workbook.pivotCaches![0].fields[3].sharedItems.map(item => item.value)).toContainEqual({kind: "number", value: 10});
  expect(decoded.workbook.pivotCaches![0].fields[3].sharedItems.map(item => item.value)).not.toContainEqual({kind: "number", value: 99});
  expect(decoded.workbook.sheets[0].cells.find(cell => cell.row === 1 && cell.col === 3)?.value).toEqual({kind: "number", value: 99});
  const mapped = await parseXlsxWorkbook(exported.bytes);
  expect(Object.keys(mapped.document.pivotSources!)).toHaveLength(1);
  expect(new Set(Object.values(mapped.document.pivotTables!).map(report => report.sourceId)).size).toBe(1);
});

it("exports separate retained caches without refreshing reports from newer source cells", async () => {
  const imported = await parseXlsxWorkbook(await writeOoxmlArchive(pivotPackage()));
  const state = imported.document, id = "xlsx-pivot-table-2-1";
  const first = statePivotsToCore(state, new WarningBag()).preparedById.get(id)!;
  const capture = (prepared: PreparedPivotExport) => ({source: prepared.resolvedSource, definition: prepared.pivotTable.definition,
    result: prepared.result, layout: prepared.layout, locale: "en-US"});
  state.sheets["sheet-1"].cells["1,3"] = {input: "99", value: {kind: "number", value: 99}};
  state.pivotTables!["copy"] = {...state.pivotTables![id], id: "copy", name: "New capture", anchor: {row: 10, col: 4}};
  const second = statePivotsToCore(state, new WarningBag()).preparedById.get("copy")!;
  const captures = new Map([[id, capture(first)], ["copy", capture(second)]]);
  const bytes = (await serializeXlsxWorkbook(state, captures)).bytes;
  const exported = await readXlsx(bytes);
  const caches = exported.workbook.pivotCaches!;
  expect(caches).toHaveLength(2);
  expect(caches.map(cache => cache.refreshOnLoad)).toEqual([false, false]);
  // The format reader validates cache records without retaining them. Verify
  // their serialized indexes against the decoded shared items directly.
  const archive = await readOoxmlArchive(bytes);
  const firstAmounts = caches.map(cache => {
    const records = archive.parts.get(`xl/pivotCache/pivotCacheRecords${cache.cacheId}.xml`)!;
    const indexes = [...tokenizeXml(records)].flatMap(token => token.type === "start-element" && token.name.localName === "x"
      ? [Number(token.attributes.find(attribute => attribute.name.localName === "v")!.value)] : []);
    return cache.fields[3].sharedItems[indexes[3]].value;
  });
  expect(firstAmounts).toEqual(expect.arrayContaining([{kind: "number", value: 10}, {kind: "number", value: 99}]));
  const sourceCell = exported.workbook.sheets[0].cells.find(cell => cell.row === 1 && cell.col === 3);
  expect(sourceCell?.value).toEqual({kind: "number", value: 99});
  const materialized = exported.workbook.sheets[1].cells;
  for (const cell of first.layout.cells.filter(cell => cell.value !== null)) {
    const written = materialized.find(item => item.row === first.pivotTable.anchor.row + cell.offset.row && item.col === first.pivotTable.anchor.col + cell.offset.col);
    expect(written).toBeDefined();
    if (cell.value && typeof cell.value === "object" && "kind" in cell.value && cell.value.kind === "number")
      expect(written?.value).toEqual({kind: "number", value: cell.value.value});
  }
  await expect(serializeXlsxWorkbook(state, new Map())).rejects.toThrow("Missing retained Pivot export data");
});
