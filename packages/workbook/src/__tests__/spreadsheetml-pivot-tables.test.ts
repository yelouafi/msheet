import {
  createOoxmlPackage,
  writeOoxmlArchive,
  type OoxmlPackage,
} from "@msheet/ooxml";
import { describe, expect, it } from "vitest";
import {
  parseXlsxWorkbookFirstParty,
  SpreadsheetEngine,
  XlsxWorkbookFormatError,
  type XlsxCoreWorkbookRecord,
} from "../index";
import { decodeXlsxCoreWorkbook } from "../spreadsheetml-reader";
import { encodeXlsxCoreWorkbook } from "../spreadsheetml-writer";

const encoder = new TextEncoder();
const decoder = new TextDecoder();
const MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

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
  mismatchedCacheTarget?: boolean;
  recordCount?: number;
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
    .replace("<workbook", `<workbook xmlns:r="${REL_NS}"`)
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
    `<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdCache" Type="${REL_NS}/pivotCacheDefinition" Target="${options.mismatchedCacheTarget ? "../pivotCache/pivotCacheDefinition2.xml" : "../pivotCache/pivotCacheDefinition1.xml"}"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", encoder.encode(
    `<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="rIdRecords" Type="${REL_NS}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/pivotCacheDefinition1.xml", encoder.encode(
    `<pivotCacheDefinition xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" r:id="rIdRecords" recordCount="4" refreshOnLoad="1"><cacheSource type="worksheet"><worksheetSource ${options.tableSource ? 'name="SalesData"' : 'ref="A1:D5" sheet="Data"'}/></cacheSource><cacheFields count="4"><cacheField name="Region"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="Quarter"><sharedItems count="2"><s v="Q1"/><s v="Q2"/></sharedItems></cacheField><cacheField name="Channel"><sharedItems count="2"><s v="Online"/><s v="Retail"/></sharedItems></cacheField><cacheField name="Sales"><sharedItems count="0"/></cacheField></cacheFields></pivotCacheDefinition>`,
  ));
  parts.set("xl/pivotCache/pivotCacheRecords1.xml", encoder.encode(
    `<pivotCacheRecords xmlns="${MAIN_NS}" count="${options.recordCount ?? 4}"><r><x v="0"/><x v="0"/><x v="0"/><n v="10"/></r><r><x v="0"/><x v="1"/><x v="1"/><n v="20"/></r><r><x v="1"/><x v="0"/><x v="0"/><n v="30"/></r><r><x v="1"/><x v="1"/><x v="1"/><n v="40"/></r></pivotCacheRecords>`,
  ));
  parts.set("xl/pivotTables/pivotTable1.xml", encoder.encode(
    `<pivotTableDefinition xmlns="${MAIN_NS}" name="Sales Pivot" cacheId="1" compact="0" outline="0" rowGrandTotals="1" colGrandTotals="1"><location ref="E3:H7"/><pivotFields count="4"><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisCol" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisPage" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" defaultSubtotal="0" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><colFields count="1"><field x="1"/></colFields><pageFields count="1"><pageField fld="2" item="0"/></pageFields><dataFields count="1"><dataField name="Sum of Sales" fld="3" subtotal="${options.aggregation ?? "sum"}" showDataAs="normal" numFmtId="4"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0"/></pivotTableDefinition>`,
  ));
  return createOoxmlPackage(parts);
}

describe("SpreadsheetML PivotTables", () => {
  it("discovers PivotTable relationships and imports semantic definitions over worksheet data", async () => {
    const pkg = pivotPackage();
    const decoded = decodeXlsxCoreWorkbook(pkg);

    expect(decoded.workbook.pivotCaches).toEqual([{
      cacheId: 1,
      source: {
        kind: "range",
        sheetIndex: 0,
        range: { start: { row: 0, col: 0 }, end: { row: 4, col: 3 } },
      },
      fields: [
        { name: "Region", sharedItems: [{ value: { kind: "string", value: "East" } }, { value: { kind: "string", value: "West" } }] },
        { name: "Quarter", sharedItems: [{ value: { kind: "string", value: "Q1" } }, { value: { kind: "string", value: "Q2" } }] },
        { name: "Channel", sharedItems: [{ value: { kind: "string", value: "Online" } }, { value: { kind: "string", value: "Retail" } }] },
        { name: "Sales", sharedItems: [] },
      ],
      refreshOnLoad: true,
    }]);
    expect(decoded.workbook.sheets[1]?.pivotTables?.[0]).toMatchObject({
      name: "Sales Pivot",
      cacheId: 1,
      fieldCount: 4,
      rowFieldIndexes: [0],
      columnFieldIndexes: [1],
      filters: [{ kind: "report", fieldIndex: 2, mode: "include", sharedItemIndexes: [0] }],
      dataFields: [{
        fieldIndex: 3,
        name: "Sum of Sales",
        aggregation: "sum",
        displayFormat: "#,##0.00",
        valueCalculation: "normal",
      }],
      reportLayout: "tabular",
      style: { styleId: "lightGreen", bandedRows: true },
    });

    const parsed = await parseXlsxWorkbookFirstParty(await writeOoxmlArchive(pkg));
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

    const engine = new SpreadsheetEngine({
      persistence: { load: () => parsed.state, save: () => undefined },
    });
    expect(engine.getPivotTableResultState("Sales Pivot")?.region?.range.start).toEqual({
      row: 2,
      col: 4,
    });
  });

  it("rejects mismatched PivotTable-cache relationships", () => {
    expect(() => decodeXlsxCoreWorkbook(pivotPackage({ mismatchedCacheTarget: true })))
      .toThrowError(XlsxWorkbookFormatError);
  });

  it("binds a named worksheet-table PivotCache to the imported durable table", async () => {
    const parsed = await parseXlsxWorkbookFirstParty(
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
  });

  it("rejects PivotCache record-count mismatches", () => {
    expect(() => decodeXlsxCoreWorkbook(pivotPackage({ recordCount: 3 })))
      .toThrowError(/records count does not match/i);
  });

  it("keeps materialized output when a PivotTable measure is unsupported", async () => {
    const parsed = await parseXlsxWorkbookFirstParty(
      await writeOoxmlArchive(pivotPackage({ aggregation: "product" })),
    );
    expect(parsed.state.pivotSources).toEqual({});
    expect(parsed.state.pivotTables).toEqual({});
    expect(parsed.state.sheets["sheet-2"]?.cells["2,4"]?.value).toBe("STALE CACHE OUTPUT");
    expect(parsed.warnings).toEqual(expect.arrayContaining([
      expect.objectContaining({ code: "pivot-tables", sheetName: "Pivot" }),
    ]));
  });
});
