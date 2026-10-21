import {readOoxmlArchive, tokenizeXml} from "@msheet/ooxml";
import {expect, it} from "vitest";
import type {XlsxCorePivotCacheRecord, XlsxCorePivotTableRecord} from "../xlsx-core-records";
import {writeSpreadsheetMlPivotTableDefinition} from "../spreadsheetml-pivot-tables-writer";

const decoder = new TextDecoder();
const offItems = '<items count="2"><item x="0"/><item x="1"/></items>';
const onItems = '<items count="3"><item x="0"/><item x="1"/><item t="default"/></items>';
const references = [
  {name: "subtotals-enabled", sha: "fddbca9b72546701728b703b43ebb06f9810d01df6aa7e978bc5bc00a631dca0", xml: `<pivotFields count="4"><pivotField axis="axisRow" showAll="0">${onItems}</pivotField><pivotField axis="axisRow" showAll="0">${onItems}</pivotField><pivotField dataField="1" showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>`},
  {name: "subtotals-disabled", sha: "caac58dc1d7af527a5c7a28b36742162e7a710f6cd16bfd0be8da71d7885ce7d", xml: `<pivotFields count="4"><pivotField axis="axisRow" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField axis="axisRow" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField dataField="1" showAll="0" defaultSubtotal="0"/><pivotField dataField="1" showAll="0" defaultSubtotal="0"/></pivotFields>`},
  {name: "page-subtotals-disabled", sha: "5db7b56603efd50f595b325ffcbf20ac8eb65cc8596c4eff0af469c783702b06", xml: `<pivotFields count="4"><pivotField axis="axisRow" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField axis="axisPage" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField dataField="1" showAll="0" defaultSubtotal="0"/><pivotField dataField="1" showAll="0" defaultSubtotal="0"/></pivotFields>`},
  {name: "column-subtotals-disabled", sha: "7e85ece9463d9eb9fe3e2a6d29373e0edd65fc21f40b0f6117e4900a19c1570c", xml: `<pivotFields count="4"><pivotField axis="axisRow" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField axis="axisCol" showAll="0" defaultSubtotal="0">${offItems}</pivotField><pivotField dataField="1" showAll="0" defaultSubtotal="0"/><pivotField dataField="1" showAll="0" defaultSubtotal="0"/></pivotFields>`},
];

it.each(references)("pins independent Excel $name XML and provenance", async ({name, sha, xml}) => {
  const fsModule = "node:fs/promises", cryptoModule = "node:crypto";
  const {readFile} = await import(fsModule), {createHash} = await import(cryptoModule);
  const bytes = await readFile(new URL(`../../test-data/pivot-export-repair/excel-authored-${name}.xlsx`, import.meta.url));
  expect(createHash("sha256").update(bytes).digest("hex")).toBe(sha);
  const pkg = await readOoxmlArchive(bytes);
  expect(decoder.decode(pkg.parts.get("xl/pivotTables/pivotTable1.xml")).match(/<pivotFields.*?<\/pivotFields>/)?.[0]).toBe(xml);
});

const cache: XlsxCorePivotCacheRecord = {
  cacheId: 1, source: {kind: "range", sheetIndex: 0, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}},
  refreshOnLoad: false,
  fields: ["Region", "City"].map(name => ({name, sharedItems: [{value: {kind: "string", value: "East"}}, {value: {kind: "string", value: "West"}}]})),
  records: [],
};
function pivot(overrides: Partial<XlsxCorePivotTableRecord>): XlsxCorePivotTableRecord {
  return {name: "Report", cacheId: 1, fieldCount: 2, dataFieldCount: 0,
    location: {start: {row: 0, col: 3}, end: {row: 3, col: 5}}, rowFieldIndexes: [], columnFieldIndexes: [], reportFieldIndexes: [],
    dataFields: [], filters: [], subtotalFieldIndexes: [], grandTotalMode: "off", reportLayout: "tabular", showItemsWithNoDataFieldIndexes: [], sort: [],
    style: {styleId: "none", showRowHeaders: true, showColumnHeaders: true, bandedRows: false, bandedColumns: false}, ...overrides};
}
function fields(bytes: Uint8Array) {
  return decoder.decode(bytes).match(/<pivotField(?:\s[^>]*\/?>)(?:<items[^>]*>.*?<\/items><\/pivotField>)?/g);
}
function itemCounts(bytes: Uint8Array) {
  return [...tokenizeXml(bytes)].flatMap(t => t.type === "start-element" && t.name.localName === "items"
    ? [t.attributes.find(a => a.name.localName === "count")?.value] : []);
}

it.each([
  {axis: "axisRow", placement: {rowFieldIndexes: [0]}},
  {axis: "axisCol", placement: {columnFieldIndexes: [0]}},
  {axis: "axisPage", placement: {reportFieldIndexes: [0]}},
])("writes enabled and disabled $axis subtotal items with exact child counts", ({axis, placement}) => {
  const off = writeSpreadsheetMlPivotTableDefinition(pivot(placement), cache);
  expect(fields(off)).toEqual([`<pivotField axis="${axis}" defaultSubtotal="0" showAll="0">${offItems}</pivotField>`, '<pivotField defaultSubtotal="0" showAll="0"/>']);
  expect(itemCounts(off)).toEqual(["2"]);
  expect([...tokenizeXml(off)].filter(t => t.type === "start-element" && t.name.localName === "item")).toHaveLength(2);
  const on = writeSpreadsheetMlPivotTableDefinition(pivot({...placement, subtotalFieldIndexes: [0]}), cache);
  expect(fields(on)).toEqual([`<pivotField axis="${axis}" defaultSubtotal="1" showAll="0">${onItems}</pivotField>`, '<pivotField defaultSubtotal="0" showAll="0"/>']);
  expect(itemCounts(on)).toEqual(["3"]);
  expect([...tokenizeXml(on)].filter(t => t.type === "start-element" && t.name.localName === "item")).toHaveLength(3);
});

it("keeps mixed subtotal item order, hidden flags and shared indexes unchanged", () => {
  const bytes = writeSpreadsheetMlPivotTableDefinition(pivot({rowFieldIndexes: [0], columnFieldIndexes: [1], subtotalFieldIndexes: [0],
    filters: [{kind: "axis", fieldIndex: 1, mode: "exclude", sharedItemIndexes: [0]}]}), cache);
  expect(fields(bytes)).toEqual([
    `<pivotField axis="axisRow" defaultSubtotal="1" showAll="0">${onItems}</pivotField>`,
    '<pivotField axis="axisCol" defaultSubtotal="0" showAll="0"><items count="2"><item h="1" x="0"/><item x="1"/></items></pivotField>',
  ]);
  expect(itemCounts(bytes)).toEqual(["3", "2"]);
  expect([...tokenizeXml(bytes)].filter(t => t.type === "start-element" && t.name.localName === "item")).toHaveLength(5);
});

it("counts only the enabled default item for an empty shared-item collection", () => {
  const emptyCache = {...cache, fields: [{name: "Empty", sharedItems: []}, cache.fields[1]!]};
  const on = writeSpreadsheetMlPivotTableDefinition(pivot({rowFieldIndexes: [0], subtotalFieldIndexes: [0]}), emptyCache);
  expect(fields(on)).toEqual([
    '<pivotField axis="axisRow" defaultSubtotal="1" showAll="0"><items count="1"><item t="default"/></items></pivotField>',
    '<pivotField defaultSubtotal="0" showAll="0"/>',
  ]);
  expect(itemCounts(on)).toEqual(["1"]);
  expect([...tokenizeXml(on)].filter(t => t.type === "start-element" && t.name.localName === "item")).toHaveLength(1);
  const off = writeSpreadsheetMlPivotTableDefinition(pivot({rowFieldIndexes: [0]}), emptyCache);
  expect(fields(off)).toEqual(['<pivotField axis="axisRow" defaultSubtotal="0" showAll="0"/>', '<pivotField defaultSubtotal="0" showAll="0"/>']);
  expect(itemCounts(off)).toEqual([]);
  expect([...tokenizeXml(off)].filter(t => t.type === "start-element" && t.name.localName === "item")).toHaveLength(0);
});
