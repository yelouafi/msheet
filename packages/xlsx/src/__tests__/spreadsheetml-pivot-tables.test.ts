import {parseSpreadsheetMlPivotCacheDefinition} from "../spreadsheetml-pivot-tables";
import {
  createOoxmlPackage,
  type OoxmlPackage,
} from "@msheet/ooxml";
import {assertRootNamespaces} from "./fixtures/root-namespaces";
import { describe, expect, it } from "vitest";
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook as encodeWorkbook,
  parseSpreadsheetMlPivotTableDefinition,
  writeSpreadsheetMlPivotTableDefinition,
  XlsxWorkbookFormatError,
  type XlsxCoreWorkbookRecord,
} from "../index";

function encodeXlsxCoreWorkbook(source: XlsxCoreWorkbookRecord) {
  const pkg = encodeWorkbook(source);
  assertRootNamespaces(pkg);
  return pkg;
}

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
    }, {
      name: "Pivot",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 0,
      frozenColumns: 0,
      columns: [],
      rows: [],
      cells: [],
      merges: [],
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
      '<pivotCaches><pivotCache cacheId="1" r:id="rIdPivotCache1"/></pivotCaches></workbook>',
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
    `<pivotCacheDefinition xmlns="${MAIN_NS}" xmlns:r="${REL_NS}" r:id="rIdRecords" recordCount="4" refreshOnLoad="1"><cacheSource type="worksheet"><worksheetSource ref="A1:D5" sheet="Data"/></cacheSource><cacheFields count="4"><cacheField name="Region"><sharedItems count="2"><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="Quarter"><sharedItems count="2"><s v="Q1"/><s v="Q2"/></sharedItems></cacheField><cacheField name="Channel"><sharedItems count="2"><s v="Online"/><s v="Retail"/></sharedItems></cacheField><cacheField name="Sales"><sharedItems count="0"/></cacheField></cacheFields></pivotCacheDefinition>`,
  ));
  parts.set("xl/pivotCache/pivotCacheRecords1.xml", encoder.encode(
    `<pivotCacheRecords xmlns="${MAIN_NS}" count="${options.recordCount ?? 4}"><r><x v="0"/><x v="0"/><x v="0"/><n v="10"/></r><r><x v="0"/><x v="1"/><x v="1"/><n v="20"/></r><r><x v="1"/><x v="0"/><x v="0"/><n v="30"/></r><r><x v="1"/><x v="1"/><x v="1"/><n v="40"/></r></pivotCacheRecords>`,
  ));
  // Reader-tolerance input: subtotal=0 with a default item is intentionally
  // inconsistent. This legacy input is not an oracle for writer output.
  parts.set("xl/pivotTables/pivotTable1.xml", encoder.encode(
    `<pivotTableDefinition xmlns="${MAIN_NS}" name="Sales Pivot" cacheId="1" compact="0" outline="0" rowGrandTotals="1" colGrandTotals="1"><location ref="E3:H7"/><pivotFields count="4"><pivotField axis="axisRow" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisCol" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisPage" defaultSubtotal="0" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" defaultSubtotal="0" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><colFields count="1"><field x="1"/></colFields><pageFields count="1"><pageField fld="2" item="0"/></pageFields><dataFields count="1"><dataField name="Sum of Sales" fld="3" subtotal="sum" showDataAs="normal" numFmtId="4"/></dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="1" showColStripes="0"/></pivotTableDefinition>`,
  ));
  return createOoxmlPackage(parts);
}

describe("SpreadsheetML PivotTable codec", () => {
  it("discovers PivotTable relationships and decodes format-native definitions", () => {
    const decoded = decodeXlsxCoreWorkbook(pivotPackage());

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
      records: [
        ["East", "Q1", "Online", 10], ["East", "Q2", "Retail", 20],
        ["West", "Q1", "Online", 30], ["West", "Q2", "Retail", 40],
      ].map(row => row.map(value => typeof value === "number" ? {kind: "number", value} : {kind: "string", value})),
    }]);
    expect(decoded.workbook.sheets[1]?.pivotTables?.[0]).toMatchObject({
      name: "Sales Pivot",
      cacheId: 1,
      fieldCount: 4,
      rowFieldIndexes: [0],
      columnFieldIndexes: [1],
      reportFieldIndexes: [2],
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
  });

  it("retains typed and blank cache records independently of live source cells through re-export", () => {
    const parts = new Map(pivotPackage().parts);
    replaceXml(parts, "xl/pivotCache/pivotCacheRecords1.xml", () =>
      `<pivotCacheRecords xmlns="${MAIN_NS}" count="4"><r><s v="Cached"/><b v="1"/><d v="2026-01-02T00:00:00"/><n v="99"/></r><r><m/><s v=""/><e v="#DIV/0!"/><b v="0"/></r><r><x v="1"/><x v="0"/><x v="1"/><n v="-2.5"/></r><r><m/><m/><m/><m/></r></pivotCacheRecords>`);
    const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts)).workbook;
    const expected = [
      [{kind: "string", value: "Cached"}, {kind: "boolean", value: true}, {kind: "date", value: "2026-01-02T00:00:00"}, {kind: "number", value: 99}],
      [undefined, {kind: "string", value: ""}, {kind: "error", value: "#DIV/0!"}, {kind: "boolean", value: false}],
      [{kind: "string", value: "West"}, {kind: "string", value: "Q1"}, {kind: "string", value: "Retail"}, {kind: "number", value: -2.5}],
      [undefined, undefined, undefined, undefined],
    ];
    expect(decoded.pivotCaches![0].records).toEqual(expected);
    expect(decoded.sheets[0].cells.find(cell => cell.row === 1 && cell.col === 3)?.value).toEqual({kind: "number", value: 10});
    expect(decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(decoded)).workbook.pivotCaches![0].records).toEqual(expected);
  });

  it.each(['<x v="8"/>', '<n v="NaN"/>', '<b v="bad"/>', '<d v="bad"/>', '<s/>', '<e/>', '<unknown/>'])("rejects malformed cached values %s", value => {
    const parts = new Map(pivotPackage().parts);
    replaceXml(parts, "xl/pivotCache/pivotCacheRecords1.xml", xml => xml.replace('<n v="10"/>', value));
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(parts))).toThrowError(XlsxWorkbookFormatError);
  });

  it("rejects mismatched PivotTable-cache relationships", () => {
    expect(() => decodeXlsxCoreWorkbook(pivotPackage({ mismatchedCacheTarget: true })))
      .toThrowError(XlsxWorkbookFormatError);
  });

  it("maps every label, value, and rank filter operator symmetrically", () => {
    const decoded = decodeXlsxCoreWorkbook(pivotPackage()).workbook;
    const cache = decoded.pivotCaches?.[0]!;
    const pivot = decoded.sheets[1]!.pivotTables?.[0]!;
    const warnings = { add: () => undefined };
    const labelOperators = [
      "equals",
      "notEquals",
      "beginsWith",
      "endsWith",
      "contains",
      "doesNotContain",
    ] as const;
    for (const operator of labelOperators) {
      const filter = {
        kind: "label" as const,
        fieldIndex: 0,
        operator,
        value: "A*?~Z",
      };
      const parsed = parseSpreadsheetMlPivotTableDefinition(
        writeSpreadsheetMlPivotTableDefinition({ ...pivot, filters: [filter] }, cache),
        new Map(),
        warnings,
        "Pivot",
      );
      expect(parsed.filters).toEqual([filter]);
    }

    const valueOperators = [
      "equals",
      "notEquals",
      "greaterThan",
      "greaterThanOrEqual",
      "lessThan",
      "lessThanOrEqual",
      "between",
      "notBetween",
    ] as const;
    for (const operator of valueOperators) {
      const filter = {
        kind: "value" as const,
        fieldIndex: 0,
        measureIndex: 0,
        operator,
        value: 10,
        ...(operator === "between" || operator === "notBetween"
          ? { secondValue: 20 }
          : {}),
      };
      const parsed = parseSpreadsheetMlPivotTableDefinition(
        writeSpreadsheetMlPivotTableDefinition({ ...pivot, filters: [filter] }, cache),
        new Map(),
        warnings,
        "Pivot",
      );
      expect(parsed.filters).toEqual([filter]);
    }

    for (const direction of ["top", "bottom"] as const) {
      const filter = {
        kind: "rank" as const,
        fieldIndex: 0,
        measureIndex: 0,
        direction,
        count: 3,
      };
      const parsed = parseSpreadsheetMlPivotTableDefinition(
        writeSpreadsheetMlPivotTableDefinition({ ...pivot, filters: [filter] }, cache),
        new Map(),
        warnings,
        "Pivot",
      );
      expect(parsed.filters).toEqual([filter]);
    }
  });

  it("rejects PivotCache record-count mismatches", () => {
    expect(() => decodeXlsxCoreWorkbook(pivotPackage({ recordCount: 3 })))
      .toThrowError(/records count does not match/i);
  });

  it("rejects malformed supported PivotTable filters", () => {
    const missingCriteria = new Map(pivotPackage().parts);
    replaceXml(missingCriteria, "xl/pivotTables/pivotTable1.xml", (xml) => xml.replace(
      "</pivotTableDefinition>",
      '<filters count="1"><filter fld="0" type="valueGreaterThan" id="1" iMeasureFld="0"/></filters></pivotTableDefinition>',
    ));
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(missingCriteria)))
      .toThrowError(/invalid comparison criteria/i);

    const invalidReference = new Map(pivotPackage().parts);
    replaceXml(invalidReference, "xl/pivotTables/pivotTable1.xml", (xml) => xml.replace(
      "</pivotTableDefinition>",
      '<filters count="1"><filter fld="0" type="valueGreaterThan" id="1" iMeasureFld="9"><autoFilter ref="A1"><filterColumn colId="0"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn></autoFilter></filter></filters></pivotTableDefinition>',
    ));
    expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(invalidReference)))
      .toThrowError(/invalid field reference/i);
  });
});

it("accepts the same PivotTable name on different sheets", () => {
  const parts = new Map(pivotPackage().parts);
  parts.set("xl/worksheets/_rels/sheet1.xml.rels", encoder.encode(`<Relationships xmlns="${PACKAGE_REL_NS}"><Relationship Id="pivot" Type="${REL_NS}/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>`));
  parts.set("xl/pivotTables/pivotTable2.xml", parts.get("xl/pivotTables/pivotTable1.xml")!);
  parts.set("xl/pivotTables/_rels/pivotTable2.xml.rels", parts.get("xl/pivotTables/_rels/pivotTable1.xml.rels")!);
  replaceXml(parts, "[Content_Types].xml", xml => xml.replace('</Types>', '<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets.map(s => s.pivotTables?.map(p => p.name))).toEqual([["Sales Pivot"], ["Sales Pivot"]]);
});

it.each([["Sales Pivot", "sales pivot", "sales pivot1"], ["Sales Pivot", "Sales Pivot", "Sales Pivot1"], ["Café", "Cafe\u0301", "Cafe\u03011"], ["Pivot", "Pivot ", "Pivot1"], ["straße", "STRASSE", "STRASSE1"],
  ["A".repeat(254) + "9", "a".repeat(254) + "9", "a".repeat(253) + "10"]])("repairs same-sheet shared-key duplicate PivotTable names %s / %s", (first, name, expected) => {
  const parts = new Map(pivotPackage().parts);
  replaceXml(parts, "xl/pivotTables/pivotTable1.xml", xml => xml.replace('name="Sales Pivot"', `name="${first}"`));
  replaceXml(parts, "xl/worksheets/_rels/sheet2.xml.rels", xml => xml.replace('</Relationships>', `<Relationship Id="pivot2" Type="${REL_NS}/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>`));
  parts.set("xl/pivotTables/pivotTable2.xml", encoder.encode(decoder.decode(parts.get("xl/pivotTables/pivotTable1.xml")).replace(`name="${first}"`, `name="${name}"`)));
  parts.set("xl/pivotTables/_rels/pivotTable2.xml.rels", parts.get("xl/pivotTables/_rels/pivotTable1.xml.rels")!);
  replaceXml(parts, "[Content_Types].xml", xml => xml.replace('</Types>', '<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.sheets[1].pivotTables?.map(pivot => pivot.name)).toEqual([first, expected]);
  expect(decoded.warnings.filter(warning => warning.message.startsWith("Renamed PivotTable"))).toEqual([
    {code: "pivot-tables", sheetName: "Pivot", message: `Renamed PivotTable ${JSON.stringify(name)} to ${JSON.stringify(expected)} on sheet "Pivot" to keep names unique.`},
  ]);
});

it("writes per-sheet duplicate PivotTable names without changing them", () => {
  const source = decodeXlsxCoreWorkbook(pivotPackage()).workbook;
  const pivot = source.sheets[1].pivotTables![0];
  const workbook = {...source, sheets: source.sheets.map(sheet => ({...sheet, pivotTables: [{...pivot, name: "PivotTable1"}]}))};
  const decoded = decodeXlsxCoreWorkbook(encodeXlsxCoreWorkbook(workbook));
  expect(decoded.workbook.sheets.map(sheet => sheet.pivotTables?.map(pivot => pivot.name))).toEqual([["PivotTable1"], ["PivotTable1"]]);
});

it.each(["pivottable1", " PivotTable1 ", "PIVOTTABLE1"])("rejects writing same-sheet shared-key duplicate %s", name => {
  const source = decodeXlsxCoreWorkbook(pivotPackage()).workbook;
  const pivot = source.sheets[1].pivotTables![0];
  const workbook = {...source, sheets: source.sheets.map((sheet, index) => index === 0 ? sheet : {...sheet,
    pivotTables: [{...pivot, name: "PivotTable1"}, {...pivot, name}]})};
  expect(() => encodeXlsxCoreWorkbook(workbook)).toThrowError("PivotTable names must be non-empty and unique per sheet.");
});

it("reads optional pivot collection counts from their actual children", () => {
  const parts = new Map(pivotPackage().parts);
  for (const part of ["xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml", "xl/pivotTables/pivotTable1.xml"])
    replaceXml(parts, part, xml => xml.replace(/ count="[0-9]+"/g, ""));
  const decoded = decodeXlsxCoreWorkbook(createOoxmlPackage(parts));
  expect(decoded.workbook.pivotCaches).toHaveLength(1);
  expect(decoded.workbook.pivotCaches![0].fields.map(field => [field.name, field.sharedItems.length])).toEqual([
    ["Region", 2], ["Quarter", 2], ["Channel", 2], ["Sales", 0],
  ]);
  expect(decoded.workbook.pivotCaches![0].records).toHaveLength(4);
  expect(decoded.workbook.sheets[1].pivotTables).toHaveLength(1);
  expect(decoded.workbook.sheets[1].pivotTables![0]).toMatchObject({fieldCount: 4, dataFieldCount: 1, rowFieldIndexes: [0], columnFieldIndexes: [1], reportFieldIndexes: [2]});
});

it.each([
  ["xl/pivotCache/pivotCacheDefinition1.xml", "sharedItems", "A PivotCache field contains duplicate shared-items collections."],
  ["xl/pivotTables/pivotTable1.xml", "items", "A PivotTable field contains duplicate item collections."],
  ["xl/pivotTables/pivotTable1.xml", "pivotFields", "A PivotTable contains duplicate field collections."],
])("keeps duplicate %s %s collections invalid when count is omitted", (part, tag, message) => {
  const parts = new Map(pivotPackage().parts);
  replaceXml(parts, part, xml => xml.replace(/ count="[0-9]+"/g, "").replace(`</${tag}>`, `</${tag}><${tag}/>`));
  expect(() => decodeXlsxCoreWorkbook(createOoxmlPackage(parts))).toThrowError(message);
});

it("reads grouping mappings and items without optional counts", () => {
  const xml = `<pivotCacheDefinition xmlns="${MAIN_NS}"><cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:A3"/></cacheSource><cacheFields><cacheField name="Amount"><sharedItems><n v="10"/><n v="20"/></sharedItems><fieldGroup base="0"><discretePr><x v="0"/><x v="0"/></discretePr><groupItems><s v="Group"/></groupItems></fieldGroup></cacheField></cacheFields></pivotCacheDefinition>`;
  const parsed = parseSpreadsheetMlPivotCacheDefinition(encoder.encode(xml), 1, ["Data"], {add: () => {}});
  expect(parsed.fields).toEqual([{name: "Amount", sharedItems: [{value: {kind: "number", value: 10}}, {value: {kind: "number", value: 20}}],
    grouping: {baseFieldIndex: 0, discreteItemIndexes: [0, 0], groupItems: [{value: {kind: "string", value: "Group"}}]}}]);
});
