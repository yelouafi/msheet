import {readOoxmlArchive, tokenizeXml} from "@msheet/ooxml";
import {expect, it} from "vitest";
import type {XlsxCoreCellValue, XlsxCorePivotCacheRecord} from "../xlsx-core-records";
import {readXlsx, writeXlsx, type XlsxWorkbook} from "../index";
import {writeSpreadsheetMlPivotCacheDefinition, writeSpreadsheetMlPivotCacheRecords} from "../spreadsheetml-pivot-tables-writer";

// Literal oracle from fresh Excel 16.114 UI authoring, not an msheet resave.
const cases: {name: string; values: (XlsxCoreCellValue | undefined)[]; types: Record<string, string>; xml: string}[] = [
  {name: "Integer", values: [{kind: "number", value: 10}, {kind: "number", value: 20}], types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1"}, xml: '<n v="10"/><n v="20"/>'},
  {name: "Decimal", values: [{kind: "number", value: 1.5}, {kind: "number", value: 2}], types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1"}, xml: '<n v="1.5"/><n v="2"/>'},
  {name: "Negative", values: [{kind: "number", value: -3}, {kind: "number", value: -1}], types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1"}, xml: '<n v="-3"/><n v="-1"/>'},
  {name: "NumberBlank", values: [{kind: "number", value: 10}, undefined], types: {containsString: "0", containsBlank: "1", containsNumber: "1", containsInteger: "1"}, xml: '<n v="10"/><m/>'},
  {name: "Text", values: [{kind: "string", value: "East"}, {kind: "string", value: "West"}], types: {}, xml: '<s v="East"/><s v="West"/>'},
  {name: "NumberText", values: [{kind: "number", value: 10}, {kind: "string", value: "East"}], types: {containsMixedTypes: "1", containsNumber: "1", containsInteger: "1"}, xml: '<n v="10"/><s v="East"/>'},
  {name: "Dates", values: [{kind: "date", value: "2026-10-21T00:00:00"}, {kind: "date", value: "2026-10-22T00:00:00"}], types: {containsSemiMixedTypes: "0", containsNonDate: "0", containsDate: "1", containsString: "0"}, xml: '<d v="2026-10-21T00:00:00"/><d v="2026-10-22T00:00:00"/>'},
  {name: "DateBlank", values: [{kind: "date", value: "2026-10-21T00:00:00"}, undefined], types: {containsNonDate: "0", containsDate: "1", containsString: "0", containsBlank: "1"}, xml: '<d v="2026-10-21T00:00:00"/><m/>'},
  {name: "Boolean", values: [{kind: "boolean", value: true}, {kind: "boolean", value: false}], types: {}, xml: '<b v="1"/><b v="0"/>'},
  {name: "Errors", values: [{kind: "error", value: "#N/A"}, {kind: "error", value: "#DIV/0!"}], types: {}, xml: '<e v="#N/A"/><e v="#DIV/0!"/>'},
  {name: "Empty", values: [undefined], types: {containsNonDate: "0", containsString: "0", containsBlank: "1"}, xml: '<m/>'},
  {name: "TextBoolean", values: [{kind: "string", value: "East"}, {kind: "boolean", value: true}], types: {}, xml: '<s v="East"/><b v="1"/>'},
];
const decoder = new TextDecoder();
function attributes(bytes: Uint8Array, name: string) {
  return [...tokenizeXml(bytes)].flatMap(token => token.type === "start-element" && token.name.localName === name
    ? [Object.fromEntries(token.attributes.map(a => [a.name.localName, a.value]))] : []);
}
function cache(values: (XlsxCoreCellValue | undefined)[]): XlsxCorePivotCacheRecord {
  return {cacheId: 1, source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}},
    refreshOnLoad: false, fields: [{name: "Value", sharedItems: values.map(value => ({value}))}],
    records: [[values[0]], [values[1] ?? values[0]]]};
}

it("pins the fresh Excel type matrix, inline records and provenance independently of the writer", async () => {
  const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
  const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
  const bytes = await readFile(new URL("../../test-data/pivot-export-repair/excel-authored-type-matrix.xlsx", import.meta.url));
  expect(createHash("sha256").update(bytes).digest("hex")).toBe("fc52ff05c8a34f696e178e597c97c13f8406b66e71cf74e9e18246415373be51");
  const pkg = await readOoxmlArchive(bytes);
  const definition = pkg.parts.get("xl/pivotCache/pivotCacheDefinition1.xml")!;
  expect(attributes(definition, "cacheField").map(field => field.name)).toEqual(["Integer", "Decimal", "Negative", "NumberBlank", "Text", "NumberText", "Dates", "DateBlank", "Boolean", "Errors", "Empty", "TextBoolean"]);
  // Excel uses inline records here. count and optional extrema are deliberately
  // independent of the type-attribute oracle for our legal shared/indexed form.
  expect(attributes(definition, "sharedItems").map(attrs => Object.fromEntries(Object.entries(attrs).filter(([name]) => name.startsWith("contains"))))).toEqual(cases.map(c => c.types));
  expect(attributes(definition, "sharedItems").map(a => a.count ?? "0")).toEqual(["0", "0", "0", "0", "0", "0", "0", "0", "0", "0", "0", "0"]);
  const records = pkg.parts.get("xl/pivotCache/pivotCacheRecords1.xml")!;
  expect(attributes(records, "pivotCacheRecords")).toMatchObject([{count: "2"}]);
  expect(decoder.decode(records).match(/<r>.*<\/r>/)?.[0]).toBe('<r><n v="10"/><n v="1.5"/><n v="-3"/><n v="10"/><s v="East"/><n v="10"/><d v="2026-10-21T00:00:00"/><d v="2026-10-21T00:00:00"/><b v="1"/><e v="#N/A"/><m/><s v="East"/></r><r><n v="20"/><n v="2"/><n v="-1"/><m/><s v="West"/><s v="East"/><d v="2026-10-22T00:00:00"/><m/><b v="0"/><e v="#DIV/0!"/><m/><b v="1"/></r>');
});

it.each(cases)("writes Excel type attributes, values and indexed records for $name", ({name, values, types, xml}) => {
  // Include a duplicate record while shared items keep their original order.
  const input = {...cache(values), records: [[values[0]], [values[values.length - 1]], [values[0]]]};
  const definition = writeSpreadsheetMlPivotCacheDefinition(input, ["Data"], "rIdRecords");
  expect(decoder.decode(definition).match(/<sharedItems[^>]*>(.*?)<\/sharedItems>/)?.[1]).toBe(xml);
  expect(attributes(definition, "pivotCacheDefinition")).toMatchObject([{recordCount: "3", createdVersion: "3"}]);
  expect(decoder.decode(writeSpreadsheetMlPivotCacheRecords(input))).toBe(`<?xml version="1.0" encoding="UTF-8"?><pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3"><r><x v="0"/></r><r><x v="${name === "Empty" ? "0" : "1"}"/></r><r><x v="0"/></r></pivotCacheRecords>`);
  expect(attributes(definition, "sharedItems")).toEqual([{count: name === "Empty" ? "1" : "2", ...types}]);
});

it.each([
  {name: "date/number", xml: '<d v="2026-10-21T00:00:00"/><n v="10"/>', count: "2", values: [{kind: "date", value: "2026-10-21T00:00:00"}, {kind: "number", value: 10}], types: {containsSemiMixedTypes: "0", containsString: "0", containsDate: "1", containsNumber: "1", containsInteger: "1", containsMixedTypes: "1"}},
  {name: "date/string", xml: '<d v="2026-10-21T00:00:00"/><s v="East"/>', count: "2", values: [{kind: "date", value: "2026-10-21T00:00:00"}, {kind: "string", value: "East"}], types: {containsDate: "1", containsMixedTypes: "1"}},
  {name: "integer/fraction", xml: '<n v="10"/><n v="1.5"/>', count: "2", values: [{kind: "number", value: 10}, {kind: "number", value: 1.5}], types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1"}},
  {name: "number/boolean", xml: '<n v="10"/><b v="1"/>', count: "2", values: [{kind: "number", value: 10}, {kind: "boolean", value: true}], types: {containsNumber: "1", containsInteger: "1", containsMixedTypes: "1"}},
  {name: "decimal/error", xml: '<n v="1.5"/><e v="#N/A"/>', count: "2", values: [{kind: "number", value: 1.5}, {kind: "error", value: "#N/A"}], types: {containsNumber: "1", containsMixedTypes: "1"}},
  {name: "boolean/error/text", xml: '<b v="1"/><e v="#N/A"/><s v="East"/>', count: "3", values: [{kind: "boolean", value: true}, {kind: "error", value: "#N/A"}, {kind: "string", value: "East"}], types: {}},
] as const)("uses Office string classes for $name", ({values, types, count, xml}) => {
  const input = {...cache([...values]), records: values.map(value => [value])};
  const definition = writeSpreadsheetMlPivotCacheDefinition(input, ["Data"], "rIdRecords");
  expect(attributes(definition, "sharedItems")).toEqual([{count, ...types}]);
  expect(decoder.decode(definition).match(/<sharedItems[^>]*>(.*?)<\/sharedItems>/)?.[1]).toBe(xml);
  expect(decoder.decode(writeSpreadsheetMlPivotCacheRecords(input)).match(/<r>.*<\/r>/)?.[0]).toBe(count === "3" ? '<r><x v="0"/></r><r><x v="1"/></r><r><x v="2"/></r>' : '<r><x v="0"/></r><r><x v="1"/></r>');
});

it("keeps groupItems count-only and preserves group values and mapping", () => {
  const base = cache([{kind: "number", value: 10}, {kind: "number", value: 20}]);
  const input: XlsxCorePivotCacheRecord = {...base, fields: [{...base.fields[0]!, grouping: {baseFieldIndex: 0, discreteItemIndexes: [0, 0], groupItems: [{value: {kind: "number", value: 1}}]}}]};
  const xml = decoder.decode(writeSpreadsheetMlPivotCacheDefinition(input, ["Data"], "rIdRecords"));
  expect(xml.match(/<fieldGroup.*?<\/fieldGroup>/)?.[0]).toBe('<fieldGroup base="0"><discretePr count="2"><x v="0"/><x v="0"/></discretePr><groupItems count="1"><n v="1"/></groupItems></fieldGroup>');
});


function workbook(input: XlsxCorePivotCacheRecord): XlsxWorkbook {
  return {dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true, styles: [{}],
    sheets: [{name: "Data", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0, columns: [], rows: [], cells: [], merges: []}], pivotCaches: [input]};
}

it("publicly rewrites all twelve actual Excel inline field types without changing records", async () => {
  const fsModule = "node:fs/promises";
  const {readFile} = await import(fsModule);
  const bytes = await readFile(new URL("../../test-data/pivot-export-repair/excel-authored-type-matrix.xlsx", import.meta.url));
  const source = await readXlsx(bytes);
  expect(source.workbook.pivotCaches).toHaveLength(1);
  expect(source.workbook.pivotCaches![0].fields).toHaveLength(12);
  const out = await readOoxmlArchive(await writeXlsx(source.workbook));
  expect(attributes(out.parts.get("xl/pivotCache/pivotCacheDefinition1.xml")!, "sharedItems")).toEqual(cases.map(c => ({count: "0", ...c.types})));
  const raw = decoder.decode(out.parts.get("xl/pivotCache/pivotCacheRecords1.xml"));
  expect(attributes(out.parts.get("xl/pivotCache/pivotCacheRecords1.xml")!, "pivotCacheRecords")).toEqual([{count: "2"}]);
  expect(raw.match(/<r>.*<\/r>/)?.[0]).toBe('<r><n v="10"/><n v="1.5"/><n v="-3"/><n v="10"/><s v="East"/><n v="10"/><d v="2026-10-21T00:00:00"/><d v="2026-10-21T00:00:00"/><b v="1"/><e v="#N/A"/><m/><s v="East"/></r><r><n v="20"/><n v="2"/><n v="-1"/><m/><s v="West"/><s v="East"/><d v="2026-10-22T00:00:00"/><m/><b v="0"/><e v="#DIV/0!"/><m/><b v="1"/></r>');
});

it.each([
  {name: "decimal", value: {kind: "number", value: 1.5}, types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1"}, xml: '<n v="1.5"/>'},
  {name: "date", value: {kind: "date", value: "2026-10-21T00:00:00"}, types: {containsSemiMixedTypes: "0", containsString: "0", containsNumber: "1", containsInteger: "1", containsDate: "1", containsMixedTypes: "1"}, xml: '<d v="2026-10-21T00:00:00"/>'},
  {name: "string", value: {kind: "string", value: "East"}, types: {containsNumber: "1", containsInteger: "1", containsMixedTypes: "1"}, xml: '<s v="East"/>'},
  {name: "blank", value: undefined, types: {containsString: "0", containsNumber: "1", containsInteger: "1", containsBlank: "1"}, xml: '<m/>'},
] as const)("publicly unions dictionary and inline $name values after a non-database field", async ({value, types, xml}) => {
  const input: XlsxCorePivotCacheRecord = {...cache([{kind: "number", value: 10}]),
    fields: [{name: "Derived", databaseField: false, sharedItems: [], grouping: {baseFieldIndex: 1, groupItems: [{value: {kind: "string", value: "Group"}}]}}, {name: "Value", sharedItems: [{value: {kind: "number", value: 10}}]}],
    records: [[{kind: "number", value: 10}], [value], [{kind: "number", value: 10}]]};
  const out = await readOoxmlArchive(await writeXlsx(workbook(input)));
  const definition = out.parts.get("xl/pivotCache/pivotCacheDefinition1.xml")!;
  expect(attributes(definition, "cacheFields")).toEqual([{count: "2"}]);
  expect(attributes(definition, "cacheField")).toEqual([{databaseField: "0", name: "Derived", numFmtId: "0"}, {name: "Value", numFmtId: "0"}]);
  expect(attributes(definition, "groupItems")).toEqual([{count: "1"}]);
  expect(attributes(definition, "sharedItems")).toEqual([{count: "1", ...types}]);
  expect(decoder.decode(definition).match(/<sharedItems[^>]*>(.*?)<\/sharedItems>/)?.[1]).toBe('<n v="10"/>');
  const records = out.parts.get("xl/pivotCache/pivotCacheRecords1.xml")!;
  expect(attributes(records, "pivotCacheRecords")).toEqual([{count: "3"}]);
  expect(decoder.decode(records).match(/<r>.*<\/r>/)?.[0]).toBe(`<r><x v="0"/></r><r>${xml}</r><r><x v="0"/></r>`);
});

it.each([{name: "short", record: []}, {name: "long", record: [{kind: "number", value: 10}, {kind: "number", value: 20}]}] as const)("rejects malformed public cache record width $name", async ({record}) => {
  await expect(writeXlsx(workbook({...cache([]), records: [record]}))).rejects.toMatchObject({code: "invalid-file", message: "PivotCache 1 record width does not match its fields."});
});

it("keeps exact empty dictionary and no-record output", () => {
  const input = {...cache([]), records: []};
  expect(decoder.decode(writeSpreadsheetMlPivotCacheDefinition(input, ["Data"], "rIdRecords"))).toBe('<?xml version="1.0" encoding="UTF-8"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" createdVersion="3" minRefreshableVersion="3" recordCount="0" refreshOnLoad="0" refreshedVersion="8" saveData="1" r:id="rIdRecords"><cacheSource type="worksheet"><worksheetSource ref="A1:A3" sheet="Data"/></cacheSource><cacheFields count="1"><cacheField name="Value" numFmtId="0"><sharedItems containsNonDate="0" containsSemiMixedTypes="0" containsString="0" count="0"/></cacheField></cacheFields></pivotCacheDefinition>');
  expect(decoder.decode(writeSpreadsheetMlPivotCacheRecords(input))).toBe('<?xml version="1.0" encoding="UTF-8"?><pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0"/>');
});
