import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { decodeDocumentAuthored } from "../decode-document-authored";
import { reconstructDocumentResults } from "../reconstruct-document-results";
import { validateDocumentPivotConsumers } from "../features/document-pivot-consumers";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const limits = resolveCalculationLimits(), budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Group"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "3"},
    {row: 2, col: 0, input: "West"}, {row: 2, col: 1, input: "7"},
  ]});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 1, col: 1},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["group", "amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["group"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: "sheet-2", definition: {
    ranges: [], scope: {kind: "pivotTableValues", pivotTableId: "pivot-1", measureId: "sum"},
    condition: {type: "blank", operator: "nonBlank"}, format: {bold: true},
  }})).status).toBe("committed");
  expect((await runtime.execute({kind: "name.setPivotResult", name: "ReportValues", pivotId: "pivot-1"})).status).toBe("committed");
  const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  return {runtime, document};
}
function reconstruct(runtime: WorkbookRuntime, input: any) {
  const {results, ...authored} = input, shared = budget();
  const decoded = decodeDocumentAuthored(authored, shared);
  return reconstructDocumentResults({document: decoded.document, identities: runtime.read().state.identities}, results,
    createFormulaEnvironment([]), limits, shared);
}

it("verifies names and conditional-format coverage against retained manual results", async () => {
  const {runtime, document} = await fixture();
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "East"}]});
  const updated = JSON.parse(JSON.stringify(runtime.snapshot().document())); updated.namedRanges = document.namedRanges;
  expect(reconstruct(runtime, updated).status).toBe("prepared");
});

it("rejects wrong name owners/rectangles and scoped ranges before replay can repair them", async () => {
  const {runtime, document} = await fixture(), before = runtime.read();
  for (const mutate of [
    (input: any) => {Object.values<any>(input.namedRanges)[0].source.pivotTableId = "missing";},
    (input: any) => {Object.values<any>(input.namedRanges)[0].end.row++;},
    (input: any) => {Object.values<any>(input.namedRanges)[0].sheetId = "sheet-1";},
    (input: any) => {input.sheets["sheet-2"].conditionalFormats[0].ranges = [];},
    (input: any) => {input.sheets["sheet-2"].conditionalFormats[0].scope.pivotTableId = "missing";},
    (input: any) => {input.sheets["sheet-1"].conditionalFormats = input.sheets["sheet-2"].conditionalFormats; input.sheets["sheet-2"].conditionalFormats = [];},
  ]) {
    const input = JSON.parse(JSON.stringify(document)); mutate(input);
    expect(() => reconstruct(runtime, input)).toThrow(TypeError);
  }
  expect(runtime.read()).toBe(before);
});

it("retains removed-measure rules only with empty materialized coverage", async () => {
  const {runtime, document} = await fixture();
  document.sheets["sheet-2"].conditionalFormats[0].scope.measureId = "removed";
  expect(() => reconstruct(runtime, document)).toThrow(TypeError);
  document.sheets["sheet-2"].conditionalFormats[0].ranges = [];
  expect(reconstruct(runtime, document).status).toBe("prepared");
});

it("preserves historical named rectangles for empty results and charges validation work", async () => {
  const {runtime, document} = await fixture(), state = runtime.read().state;
  const names = document.namedRanges;
  const results = {...state.calculation.pivots, "pivot-1": {...state.calculation.pivots["pivot-1"],
    layout: {...state.calculation.pivots["pivot-1"].layout, width: 0, height: 0, cells: []}}};
  expect(() => validateDocumentPivotConsumers(names, {}, state.document.pivotTables, results, budget())).not.toThrow();
  expect(() => validateDocumentPivotConsumers(names, state.document.sheets, state.document.pivotTables,
    state.calculation.pivots, budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
