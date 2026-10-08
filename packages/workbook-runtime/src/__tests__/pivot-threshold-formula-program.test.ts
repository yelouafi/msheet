import { expect, it } from "vitest";
import { createPivotFormulaProgram, extendPivotFormulaProgram, getPivotThresholdFormulaPlacement, movePivotFormulaProgram, readPivotThresholdFormulaProgram, transformPivotFormulaReferences } from "../features/pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "old", name: "Old"}, destination = {id: "new", name: "New"};
function initial() {
  return createPivotFormulaProgram({formula: "=B2+Old!$A$1", formulaAnchor: {row: 1, col: 1},
    reportAnchor: {row: 10, col: 10}, host}, budget());
}
it("retains a threshold basis outside the report and changes implicit host on movement", () => {
  const original = initial();
  const moved = movePivotFormulaProgram(original, {host: destination, anchor: {row: 0, col: 0}}, budget());
  expect(readPivotThresholdFormulaProgram(moved, budget())).toEqual({cell: {row: 1, col: 1}, formula: "=B2+Old!$A$1"});
  const edited = extendPivotFormulaProgram(moved, destination, "row", new AxisSplice("insert", 5, 0, 2), budget());
  expect(readPivotThresholdFormulaProgram(edited, budget())).toEqual({cell: {row: 3, col: 1}, formula: "=B4+Old!$A$1"});
  expect(getPivotThresholdFormulaPlacement(edited, budget())).toEqual({cell: {row: 3, col: 1}, host: destination});
  expect(readPivotThresholdFormulaProgram(original, budget()).cell).toEqual({row: 1, col: 1});
});
it("keeps a deleted threshold basis while preserving reference tombstones through lifecycle edits", () => {
  let program = extendPivotFormulaProgram(initial(), host, "row", new AxisSplice("delete", 20, 1, 2), budget());
  expect(readPivotThresholdFormulaProgram(program, budget())).toEqual({cell: {row: 1, col: 1}, formula: "=#REF!+Old!$A$1"});
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: "old", oldName: "Old", newName: "Renamed"}, budget());
  program = movePivotFormulaProgram(program, {host: destination, anchor: {row: 0, col: 0}}, budget());
  program = transformPivotFormulaReferences(program, {kind: "deleteSheet", sheetId: "old", sheetName: "Renamed"}, budget());
  expect(readPivotThresholdFormulaProgram(program, budget())).toEqual({cell: {row: 1, col: 1}, formula: "=#REF!+#REF!"});
  expect(getPivotThresholdFormulaPlacement(program, budget())).toEqual({cell: {row: 1, col: 1}, host: destination});
});
it("projects historical anchors beyond the destination grid without treating them as cells", () => {
  let program = createPivotFormulaProgram({formula: "=B101", formulaAnchor: {row: 100, col: 1}, reportAnchor: {row: 0, col: 0}, host}, budget());
  program = movePivotFormulaProgram(program, {host: destination, anchor: {row: 0, col: 0}}, budget());
  program = extendPivotFormulaProgram(program, destination, "row", new AxisSplice("insert", 5, 0, 2), budget());
  expect(readPivotThresholdFormulaProgram(program, budget())).toEqual({cell: {row: 102, col: 1}, formula: "=#REF!"});
  expect(getPivotThresholdFormulaPlacement(program, createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1}))))
    .toEqual({cell: {row: 102, col: 1}, host: destination});
  expect(() => readPivotThresholdFormulaProgram(program,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow("maxExpressionSteps");
});
