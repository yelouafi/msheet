import { expect, it, vi } from "vitest";
import { createPivotFormulaProgram, extendPivotFormulaProgram, readPivotFormulaProgram, readPivotThresholdFormulaProgram, transformPivotFormulaReferences } from "../features/pivot-formula-program";
import { decodeDocumentPivotFormulaProgram } from "../features/document-pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "report", name: "Report"}, target = {id: "data", name: "Data"};
const owner = {sheetId: host.id, sheetName: host.name, anchor: {row: 0, col: 0}};
const regions = () => [{id: "other-pivot", range: {start: {row: 4, col: 1}, end: {row: 7, col: 2}}, destination: {row: 4, col: 1}}];
function saved() {
  const program = createPivotFormulaProgram({formula: "=SUM(Data!B6:B9)", formulaAnchor: {row: 1, col: 1}, reportAnchor: owner.anchor, host}, budget());
  return extendPivotFormulaProgram(program, target, "row", new AxisSplice("insert", 20, 5, 3), budget(), regions());
}
it("replays captured ownership through successive structural edits and a rename", () => {
  const first = saved();
  expect(readPivotFormulaProgram(first, {row: 1, col: 1}, budget()).formula).toBe("=SUM((Data!B6:B8,Data!B12))");
  let second = extendPivotFormulaProgram(first, target, "row", new AxisSplice("insert", 23, 0, 2), budget(),
    regions().map(region => ({...region, destination: {row: 6, col: 1}})));
  second = transformPivotFormulaReferences(second, {kind: "renameSheet", sheetId: "data", oldName: "Data", newName: "Changed"}, budget());
  const loaded = decodeDocumentPivotFormulaProgram(JSON.parse(JSON.stringify(second)), owner, budget());
  expect(readPivotFormulaProgram(loaded, {row: 1, col: 1}, budget()).formula).toBe("=SUM((Changed!B8:B10,Changed!B14))");
  expect(readPivotThresholdFormulaProgram(loaded, budget()).formula).toBe("=SUM((Changed!B8:B10,Changed!B14))");
});
it("owns captured regions independently of later layout mutation", () => {
  const input = regions(), initial = createPivotFormulaProgram({formula: "=Data!B6", formulaAnchor: {row: 1, col: 1}, reportAnchor: owner.anchor, host}, budget());
  const next = extendPivotFormulaProgram(initial, target, "row", new AxisSplice("delete", 20, 5, 2), budget(), input);
  input[0].range.end.row = 4; input[0].destination.row = 0;
  expect(readPivotFormulaProgram(next, {row: 1, col: 1}, budget()).formula).toBe("=Data!B6");
  expect(initial.transforms).toEqual([]);
});
it("rejects impossible or ambiguous historical regions at loading", () => {
  for (const corrupt of [
    (steps: any[]) => {steps[0].generatedRegions[0].destination.row++;},
    (steps: any[]) => {steps[0].generatedRegions[0].range.end.row = 20;},
    (steps: any[]) => {steps[0].generatedRegions.push({...steps[0].generatedRegions[0], id: "overlap"});},
  ]) {
    const input = JSON.parse(JSON.stringify(saved())); corrupt(input.transforms);
    expect(() => decodeDocumentPivotFormulaProgram(input, owner, budget())).toThrow();
  }
});
it("rejects region accessor entries without executing them and enforces decoding budgets", () => {
  const input = JSON.parse(JSON.stringify(saved())), getter = vi.fn();
  Object.defineProperty(input.transforms[0].generatedRegions, "0", {get: getter});
  expect(() => decodeDocumentPivotFormulaProgram(input, owner, budget())).toThrow("entry");
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotFormulaProgram(saved(), owner,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
