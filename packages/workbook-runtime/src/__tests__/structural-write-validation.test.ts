import { prepareStructuralCandidate } from "../prepare-structural-candidate";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { createCommandBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { ValidationStep } from "../model/validation-step";
import { validateCommandWrites } from "../validate-command-writes";

const limits = resolveCalculationLimits(), registry = createFormulaEnvironment([]);
function validate(steps: ValidationStep[]) {
  const state = new WorkbookRuntime({rows: 20, cols: 20}, () => {}).read().state;
  const sheet = state.document.sheets["sheet-1"];
  const candidate = ownData({...state, document: {...state.document, sheets: {...state.document.sheets,
    [sheet.id]: {...sheet, dataValidationRules: [{id: "reject-all", ranges: [{start: {row: 0, col: 0}, end: {row: 19, col: 19}}],
      condition: {kind: "customFormula" as const, formula: "=1=0", formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject" as const}]}}}});
  return validateCommandWrites(candidate, steps, registry, limits, createCommandBudget(limits))
    .map(({row, col}) => ({row, col}));
}
const write = (row: number, col: number): ValidationStep => ({command: {kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input: "bad"}]}});
const splice = (axis: "row" | "col", kind: "insert" | "delete", index: number, count: number, size = 20): ValidationStep =>
  ({structuralSplice: {sheetId: "sheet-1", axis, kind, size, index, count}});

it.each(["row", "col"] as const)("tracks fixed-lane %s receipts without touching adjacent inputs", axis => {
  const inside = {row: 3, col: 3}, outside = axis === "row" ? {row: 3, col: 2} : {row: 2, col: 3};
  const receipt: ValidationStep = {structuralSplice: {sheetId: "sheet-1", axis, kind: "insert", size: 20, index: 2, count: 2, lane: {start: 3, end: 3}}};
  expect(validate([write(inside.row, inside.col), write(outside.row, outside.col), receipt])).toEqual([{...inside, [axis]: 5}, outside]);
  expect(validate([write(inside.row, inside.col), {...receipt, structuralSplice: {...receipt.structuralSplice, kind: "delete", index: 0, count: 20}}])).toEqual([]);
  expect(validate([receipt])).toEqual([]);
});

it.each(["row", "col"] as const)("tracks surviving explicit writes through %s splices", axis => {
  const coord = axis === "row" ? {row: 7, col: 3} : {row: 3, col: 7};
  expect(validate([write(3, 3), splice(axis, "insert", 2, 5), splice(axis, "delete", 4, 1, 25)]))
    .toEqual([coord]);
});

it("discards deleted writes without validating replacement occupants or newly inserted cells", () => {
  expect(validate([write(3, 3), splice("row", "delete", 3, 1), splice("row", "insert", 3, 1, 19)])).toEqual([]);
  expect(validate([splice("row", "insert", 2, 1)])).toEqual([]);
  expect(validate([splice("col", "delete", 2, 1)])).toEqual([]);
});

it("keeps later writes at their own coordinates and coalesces rewritten destinations", () => {
  expect(validate([write(3, 3), splice("row", "insert", 2, 2), write(3, 3), write(5, 3)]))
    .toEqual([{row: 5, col: 3}, {row: 3, col: 3}]);
});

it("composes structural destinations with merge removal and row permutations", () => {
  expect(validate([write(3, 3), splice("row", "insert", 2, 2),
    {command: {kind: "cells.merge", mode: "all", coveredContent: "discard", sheetId: "sheet-1", range: {start: {row: 4, col: 3}, end: {row: 5, col: 3}}}}])).toEqual([]);
  expect(validate([write(3, 3), splice("row", "insert", 2, 2),
    {command: {kind: "cells.write", sheetId: "sheet-1", writes: []}, rowPermutation: {
      sheetId: "sheet-1", bounds: {topLeft: {row: 4, col: 3}, bottomRight: {row: 5, col: 3}}, sourceRows: [5, 4]}}]))
    .toEqual([{row: 4, col: 3}]);
});

it("returns the prepared splice as validation provenance from the private structural root", () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {}), before = runtime.read();
  const result = prepareStructuralCandidate(before.state, "sheet-1", "row", "insert", 2, 2,
    registry, limits, new Date(0), createCommandBudget(limits));
  expect(result.status).toBe("prepared");
  expect(result.validationSteps).toEqual([{structuralSplice: {sheetId: "sheet-1", axis: "row", kind: "insert", size: 22, index: 2, count: 2}}]);
  expect(validate([write(3, 3), ...result.validationSteps!])).toEqual([{row: 5, col: 3}]);
  expect(runtime.read()).toBe(before);
});
