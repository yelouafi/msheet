import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {readFileSync, readdirSync} from "node:fs";
import {beforeEach, afterEach, expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookRuntime, preparedWorkbookLoadDocument, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../src/runtime";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
beforeEach(() => {vi.spyOn(Date, "now").mockReturnValue(1000); vi.spyOn(Math, "random").mockReturnValue(42 / 4294967296);});
afterEach(() => {vi.restoreAllMocks();});
async function roundtrip(bytes: Uint8Array) {
  const adapter = new RuntimeWorkbookXlsxAdapter(options), native = new RuntimeMsheetFormatAdapter({...options, resultAgreement: "strict"});
  const prepared = await adapter.prepareImport(bytes), document = preparedWorkbookLoadDocument(prepared.prepared);
  const yielded = await adapter.prepareImport(bytes, {async yieldControl() {}});
  expect(preparedWorkbookLoadDocument(yielded.prepared)).toEqual(document);
  expect(yielded.diagnostics).toEqual(prepared.diagnostics);
  expect(yielded.report).toEqual(prepared.report);
  const encoded = await native.exportPrepared(prepared.prepared), restored = await native.prepareImport(encoded.bytes);
  expect(encoded.diagnostics).toEqual([]);
  expect(restored.diagnostics).toEqual([]);
  expect(restored.report).toEqual({resultsCompared: false, changedCells: 0, changedPivots: 0, droppedClaimCells: 0,
    resourceErrors: 0, samples: [], semanticsChanged: false, savedSemantics: 5});
  expect(preparedWorkbookLoadDocument(restored.prepared)).toEqual(document);
  expect(await adapter.import(bytes)).toEqual({document, diagnostics: prepared.diagnostics});
  return {document, diagnostics: prepared.diagnostics};
}

const corpus = new URL("../../xlsx/test-data/xlsx-corpus/", import.meta.url);
const fixtures = readdirSync(corpus, {recursive: true}).filter((name): name is string => typeof name === "string" && name.endsWith(".xlsx")).sort();
it("covers every XLSX fixture in the repository corpus", () => {expect(fixtures).toHaveLength(19);});
it.each(fixtures)("strictly round trips prepared %s through native bytes and agrees with document import", async name => {
  await roundtrip(readFileSync(new URL(name, corpus)));
});

it.each(["range", "table"] as const)("strictly round trips synthetic %s filters and manual hiding with captured pivots, total overrides, spills, volatility and names", async kind => {
  const source = createWorkbookRuntime({...options, rows: 20, cols: 12}, error => {throw error;});
  const sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {expect((await source.execute(command)).status).toBe("committed");};
  try {
    await commit({kind: "cells.write", sheetId, writes: [
      {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "7"}, {row: 2, col: 0, input: "3"},
      {row: 0, col: 2, input: "=SEQUENCE(2,2,10,5)"}, {row: 4, col: 2, input: "=NOW()"},
      {row: 5, col: 2, input: "=RAND()"}, {row: 6, col: 2, input: "=C6+1"}, {row: 7, col: 2, input: "=AmountTotal"},
      {row: 8, col: 2, input: "=SUBTOTAL(109,A2:A3)"},
    ]});
    await commit({kind: "name.setFormula", sheetId, name: "AmountTotal", scope: {kind: "workbook"}, baseCell: {row: 0, col: 0}, refersTo: "=SUM(A2:A3)"});
    const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
    if (kind === "table") {
      await commit({kind: "table.create", sheetId, name: "Amounts", ...range});
      await commit({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
      await commit({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "Custom total"}]});
    }
    await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 5},
      source: kind === "table" ? {kind, tableId: "table-1", refreshPolicy: "manual"}
        : {kind, sheetId, range, fieldIds: ["amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false,
        measures: [{id: "sum", caption: "Total", sourceFieldId: kind === "table" ? source.snapshot().tables["table-1"].columns[0].id : "amount", summarizeBy: "sum"}]}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "70"}]});
    await commit({kind: "filter.set", target: kind === "table" ? {kind, sheetId, tableId: "table-1"} : {kind, sheetId},
      ...(kind === "range" ? {range, hasHeaders: true} : {}), criteria: {0: {type: "greaterThan", value: 5}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    const exported = await new RuntimeWorkbookXlsxAdapter(options).export(source.snapshot().document());
    expect(exported.diagnostics).toEqual([]);
    const {document, diagnostics} = await roundtrip(exported.bytes);
    expect(diagnostics).toEqual([]);
    expect(document.sheetOrder).toEqual(["sheet-1"]);
    expect(document.sheets[sheetId].hiddenRows).toEqual({});
    expect(readSheetFilteredRows(document, "sheet-1")).toEqual({1: true, 2: true});
    expect(Object.keys(document.pivotTables)).toHaveLength(1);
    expect(Object.keys(document.results.pivots)).toHaveLength(1);
    const pivot = Object.values(document.results.pivots)[0];
    expect(pivot.sourceSnapshot.records).toHaveLength(2);
    expect(pivot.sourceSnapshot.records.map(record => Object.values(record))).toEqual([[{kind: "number", value: 7}], [{kind: "number", value: 3}]]);
    expect(document.results.cells[sheetId]).toContainEqual({row: 1, col: 3, data: {value: {kind: "number", value: 25}, spill: {kind: "child", anchor: {row: 0, col: 2}}}});
    expect(document.results.cells[sheetId]).toContainEqual({row: 8, col: 2, data: {value: {kind: "number", value: 0}}});
    expect(Object.values(document.namedRanges)).toHaveLength(1);
    expect(Object.values(document.tables)).toHaveLength(kind === "table" ? 1 : 0);
    if (kind === "table") expect(Object.values(document.tables)[0].columns[0].totalOverride).toEqual({kind: "literal", input: "Custom total", value: "Custom total", source: {kind: "text"}});
  } finally {source.dispose();}
});
