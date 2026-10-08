import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareCellShiftCandidate } from "../prepare-cell-shift-candidate";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]), budget = (extra = {}) => createCalculationBudget(resolveCalculationLimits(extra));

it("returns fixed-lane write provenance and preserves the original version through successful preparation", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 1, input: "7"}]});
  const before = runtime.read(); let published = 0; runtime.subscribe(() => published++);
  const prepared = prepareCellShiftCandidate(before.state, "sheet-1", "row", "insert", 2, 2, 1, 2, registry, limits, new Date(0), budget());
  expect(prepared.status).toBe("prepared");
  expect(prepared.validationSteps).toEqual([{structuralSplice: {sheetId: "sheet-1", axis: "row", kind: "insert", size: 10, index: 2, count: 2, lane: {start: 1, end: 2}}}]);
  expect(runtime.read()).toBe(before); expect(published).toBe(0);
});

it("rejects invalid lanes, overflow and resource exhaustion without publishing", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9, col: 1, input: "keep"}]});
  const before = runtime.read(); let published = 0; runtime.subscribe(() => published++);
  expect(prepareCellShiftCandidate(before.state, "sheet-1", "row", "insert", 2, 1, 1, 10, registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "invalidCellShift"});
  expect(prepareCellShiftCandidate(before.state, "sheet-1", "row", "insert", 2, 1, 1, 2, registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "invalidCellShift"});
  expect(prepareCellShiftCandidate(before.state, "sheet-1", "row", "delete", 2, 1, 1, 2, registry, limits, new Date(0), budget({maxMaterializedCells: 1})))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before); expect(published).toBe(0);
});

it("uses original protected coverage and preflights names before publication", async () => {
  const runtime = new WorkbookRuntime({rows: 100, cols: 10}, () => {});
  await runtime.execute({kind: "name.setFormula", name: "Relative", sheetId: "sheet-1", baseCell: {row: 0, col: 0}, refersTo: "=A1"});
  const before = runtime.read(), sheet = before.state.document.sheets["sheet-1"];
  const protectedState = ownData({...before.state, document: {...before.state.document, sheets: {...before.state.document.sheets,
    [sheet.id]: {...sheet, protection: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, deleteRows: true}}}}}});
  expect(prepareCellShiftCandidate(protectedState, sheet.id, "row", "delete", 2, 1, 1, 2, registry, limits, new Date(0), budget()))
    .toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(prepareCellShiftCandidate(before.state, sheet.id, "row", "delete", 2, 1, 1, 2, registry, limits, new Date(0), budget({maxCellReads: 500})))
    .toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.read()).toBe(before);
});
