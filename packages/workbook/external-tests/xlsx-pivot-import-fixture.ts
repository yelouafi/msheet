import {
  createOoxmlPackage,
  type OoxmlPackage,
} from "@msheet/ooxml";
import type {
  XlsxCoreCellRecord,
  XlsxCoreWorkbookRecord,
} from "../src/xlsx-core-records";
import { encodeXlsxCoreWorkbook } from "../src/spreadsheetml-writer";

const encoder = new TextEncoder();
const decoder = new TextDecoder();
const mainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const documentRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

function replaceXml(
  parts: Map<string, Uint8Array>,
  partName: string,
  mutate: (xml: string) => string,
): void {
  const bytes = parts.get(partName);
  if (!bytes) throw new Error(`Missing PivotTable fixture part ${partName}.`);
  parts.set(partName, encoder.encode(mutate(decoder.decode(bytes))));
}

export function createPivotTableImportFixture(): OoxmlPackage {
  const cells: XlsxCoreCellRecord[] = ["Region", "Quarter", "Channel", "Sales"]
    .map((value, col) => ({ row: 0, col, value: { kind: "string" as const, value } }));
  const rows = [
    ["East", "Q1", "Online", 10],
    ["East", "Q2", "Retail", 20],
    ["West", "Q1", "Online", 30],
    ["West", "Q2", "Retail", 40],
  ] as const;
  rows.forEach((row, rowIndex) => row.forEach((value, col) => cells.push({
    row: rowIndex + 1,
    col,
    value: typeof value === "number"
      ? { kind: "number", value }
      : { kind: "string", value },
  })));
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
      cells,
      merges: [],
    }, {
      name: "Pivot",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [{ row: 2, col: 4, value: { kind: "string", value: "Sales Pivot" } }],
      merges: [],
    }],
  };
  const parts = new Map(encodeXlsxCoreWorkbook(source).parts);
  replaceXml(parts, "[Content_Types].xml", (xml) => xml.replace(
    "</Types>",
    `<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>`,
  ));
  replaceXml(parts, "xl/workbook.xml", (xml) => xml
    .replace("<workbook", `<workbook xmlns:r="${documentRelationships}"`)
    .replace(
      "</workbook>",
      '<pivotCaches><pivotCache cacheId="1" r:id="rIdPivotCache1"/></pivotCaches></workbook>',
    ));
  replaceXml(parts, "xl/_rels/workbook.xml.rels", (xml) => xml.replace(
    "</Relationships>",
    `<Relationship Id="rIdPivotCache1" Type="${documentRelationships}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
  ));
  parts.set("xl/worksheets/_rels/sheet2.xml.rels", encoder.encode(
    `<Relationships xmlns="${packageRelationships}"><Relationship Id="rIdPivot1" Type="${documentRelationships}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotTables/_rels/pivotTable1.xml.rels", encoder.encode(
    `<Relationships xmlns="${packageRelationships}"><Relationship Id="rIdCache" Type="${documentRelationships}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", encoder.encode(
    `<Relationships xmlns="${packageRelationships}"><Relationship Id="rIdRecords" Type="${documentRelationships}/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>`,
  ));
  parts.set("xl/pivotCache/pivotCacheDefinition1.xml", encoder.encode(
    `<pivotCacheDefinition xmlns="${mainNamespace}" xmlns:r="${documentRelationships}" r:id="rIdRecords" recordCount="4" refreshOnLoad="1" createdVersion="3" refreshedVersion="8" minRefreshableVersion="3"><cacheSource type="worksheet"><worksheetSource ref="A1:D5" sheet="Data"/></cacheSource><cacheFields count="4"><cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="Quarter" numFmtId="0"><sharedItems count="2"><s v="Q1"/><s v="Q2"/></sharedItems></cacheField><cacheField name="Channel" numFmtId="0"><sharedItems count="2"><s v="Online"/><s v="Retail"/></sharedItems></cacheField><cacheField name="Sales" numFmtId="0"><sharedItems containsNumber="1" minValue="10" maxValue="40"/></cacheField></cacheFields></pivotCacheDefinition>`,
  ));
  parts.set("xl/pivotCache/pivotCacheRecords1.xml", encoder.encode(
    `<pivotCacheRecords xmlns="${mainNamespace}" count="4"><r><x v="0"/><x v="0"/><x v="0"/><n v="10"/></r><r><x v="0"/><x v="1"/><x v="1"/><n v="20"/></r><r><x v="1"/><x v="0"/><x v="0"/><n v="30"/></r><r><x v="1"/><x v="1"/><x v="1"/><n v="40"/></r></pivotCacheRecords>`,
  ));
  parts.set("xl/pivotTables/pivotTable1.xml", encoder.encode(
    `<pivotTableDefinition xmlns="${mainNamespace}" name="Sales Pivot" cacheId="1" dataCaption="Values" updatedVersion="8" minRefreshableVersion="3" createdVersion="3" useAutoFormatting="1" itemPrintTitles="1" indent="0" compact="0" compactData="0" outline="0" outlineData="0"><location ref="E3:H7" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="4"><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisCol" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisPage" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" defaultSubtotal="0" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i/><i><x v="1"/></i><i t="grand"><x/></i></rowItems><colFields count="1"><field x="1"/></colFields><colItems count="3"><i/><i><x v="1"/></i><i t="grand"><x/></i></colItems><pageFields count="1"><pageField fld="2" item="0" hier="-1"/></pageFields><dataFields count="1"><dataField name="Sum of Sales" fld="3" subtotal="sum" showDataAs="normal" numFmtId="4"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0" showLastColumn="0"/></pivotTableDefinition>`,
  ));
  return createOoxmlPackage(parts);
}
