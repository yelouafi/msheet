import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareWorkbookCandidate } from "../prepare-workbook-candidate";
import { createFormulaEnvironment } from "../formula-environment";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { ownData } from "../internal/owned-data";

it("rejects a candidate whose slicer selection has no matching Pivot filter", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Slicer", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 100, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}});
  const base = runtime.read().state, object = base.document.sheetObjects["object-1"];
  if (object.kind !== "slicer") throw new Error("Expected slicer");
  const malformed = ownData({...base, document: {...base.document, sheetObjects: {...base.document.sheetObjects,
    [object.id]: {...object, slicer: {...object.slicer, selectedMemberKeys: []}}}}});
  const limits = resolveCalculationLimits();
  const result = prepareWorkbookCandidate(base, malformed, createFormulaEnvironment([]), limits, new Date(0), createCalculationBudget(limits));
  expect(result).toMatchObject({status: "rejected", code: "invalidSlicerState"});
  expect(runtime.read().state).toBe(base);
  expect(prepareWorkbookCandidate(base, base, createFormulaEnvironment([]), limits, new Date(0), createCalculationBudget(limits)).status).toBe("prepared");
});
