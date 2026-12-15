import {logicalStorageData} from "./helpers/logical-storage-data";
import { expect, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { reconstructDocumentResults } from "../reconstruct-document-results";
import { restoreDocumentIdentities } from "../restore-document-identities";
import { exportWorkbookDocument } from "../export-workbook-document";
import { createFormulaEnvironment } from "../formula-environment";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";

const limits = resolveCalculationLimits(), budget = (options = {}) => createCommandBudget(resolveCalculationLimits(options));
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "9"},
    {row: 8, col: 0, input: "=SUM(A2:A3)"}, {row: 9, col: 0, input: "=RAND()"},
  ]})).status).toBe("committed");
  expect((await runtime.execute({kind: "table.create", name: "Sales", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setRange", name: "Amounts", sheetId: "sheet-1", start: {row: 1, col: 0}, end: {row: 2, col: 0}})).status).toBe("committed");
  expect((await runtime.execute({kind: "pivot.create", name: "Summary", sheetId: "sheet-1", anchor: {row: 0, col: 5},
    source: {kind: "table", tableId: "table-1", refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: []}})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  const {results, ...authored} = document;
  return {runtime, results, authored};
}

it("reconstructs an exported workbook from decoded authored owners and retained results", async () => {
  const {runtime, authored, results} = await fixture(), shared = budget();
  const decoded = decodeDocumentAuthored(authored, shared);
  const identities = restoreDocumentIdentities(decoded.document, {}, decoded.nextBorderOrder, shared);
  const rebuilt = reconstructDocumentResults({document: decoded.document, identities}, results,
    createFormulaEnvironment(FORMULA_FUNCTION_PACKS), limits, shared);
  if (rebuilt.status !== "prepared") throw new Error(`Unexpected ${rebuilt.status}`);
  expect(exportWorkbookDocument(rebuilt.state, budget())).toEqual(runtime.snapshot().document());
  expect(logicalStorageData(decoded.document)).toEqual(logicalStorageData(runtime.read().state.document));
  authored.tables["table-1"].columns[0].name = "Changed";
  expect(decoded.document.tables["table-1"].columns[0].name).toBe("Amount");
  expect(Object.isFrozen(decoded.document)).toBe(true);
});

it("validates chart and slicer references against the catalogs decoded in the same load", async () => {
  const {authored} = await fixture();
  const pivot = Object.values(authored.pivotTables)[0] as any;
  const base = {name: "Object", sheetId: "sheet-1", zIndex: 0,
    anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 200, height: 100}};
  authored.sheetObjects = {
    chart: {...base, id: "chart", kind: "chart", chart: {source: {kind: "namedRange", name: "Amounts", orientation: "columns"}}},
    slicer: {...base, id: "slicer", kind: "slicer", slicer: {sourceId: pivot.sourceId, fieldId: authored.tables["table-1"].columns[0].id, pivotTableIds: [pivot.id]}},
  };
  expect(decodeDocumentAuthored(authored, budget()).document.sheetObjects).toEqual(authored.sheetObjects);
  authored.sheetObjects.slicer.slicer.selectedMemberKeys = [];
  expect(() => decodeDocumentAuthored(authored, budget())).toThrow("missing a connected Pivot filter");
  delete authored.sheetObjects.slicer.slicer.selectedMemberKeys;
  authored.sheetObjects.slicer.slicer.fieldId = "missing";
  expect(() => decodeDocumentAuthored(authored, budget())).toThrow("Missing slicer field");
});

it("requires the complete authored schema and rejects cross-catalog ownership corruption", async () => {
  const {authored, runtime} = await fixture(), original = runtime.read();
  for (const key of Object.keys(authored).filter(key => key !== "defaultTextColor" && key !== "colorTheme")) {
    const input = {...authored}; delete input[key];
    expect(() => decodeDocumentAuthored(input, budget()), key).toThrow(TypeError);
  }
  for (const mutate of [
    (input: any) => {input.tables["table-1"].name = "Amounts";},
    (input: any) => {Object.values<any>(input.pivotSources)[0].tableId = "missing";},
    (input: any) => {Object.values<any>(input.pivotTables)[0].sourceId = "missing";},
    (input: any) => {input.sheetOrder = [];},
    (input: any) => {input.unrecognized = true;},
  ]) {
    const input = JSON.parse(JSON.stringify(authored)); mutate(input);
    expect(() => decodeDocumentAuthored(input, budget())).toThrow(TypeError);
  }
  expect(runtime.read()).toBe(original);
});

it("never invokes top-level accessors and shares resource limits across decoding stages", async () => {
  const {authored} = await fixture(), getter = vi.fn(() => authored.sheetObjects), input = {...authored};
  Object.defineProperty(input, "sheetObjects", {get: getter});
  expect(() => decodeDocumentAuthored(input, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentAuthored(authored, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(() => decodeDocumentAuthored(authored, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
