import { expect, it } from "vitest";
import { getPivotFormulaProgramPlacement, movePivotFormulaProgram, transformPivotFormulaReferences, createPivotFormulaProgram, extendPivotFormulaProgram, readPivotFormulaProgram } from "../features/pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const report = {id: "report", name: "Report"}, data = {id: "data", name: "Data"};
const basis = {formula: "=Data!B6+$Z$20", formulaAnchor: {row: 5, col: 1}, reportAnchor: {row: 4, col: 0}, host: report};
it("composes report movement and external edits without deleting the generated caller", () => {
  const initial = createPivotFormulaProgram(basis, budget());
  const first = extendPivotFormulaProgram(initial, report, "row", new AxisSplice("delete", 30, 3, 3), budget());
  const second = extendPivotFormulaProgram(first, data, "row", new AxisSplice("insert", 30, 6, 2), budget());
  const third = extendPivotFormulaProgram(second, report, "col", new AxisSplice("insert", 30, 0, 2), budget());
  expect(readPivotFormulaProgram(third, {row: 2, col: 1}, budget())).toEqual({cell: {row: 5, col: 3}, formula: "=Data!B9+$AB$17"});
  expect(readPivotFormulaProgram(initial, {row: 2, col: 1}, budget())).toEqual({cell: {row: 6, col: 1}, formula: "=Data!B7+$Z$20"});
  expect(first.transforms).toHaveLength(1); expect(third.transforms).toHaveLength(3);
});
it("shares one program across distant generated offsets", () => {
  const program = extendPivotFormulaProgram(createPivotFormulaProgram(basis, budget()), data, "row", new AxisSplice("insert", 30, 6, 2), budget());
  expect(readPivotFormulaProgram(program, {row: 500000, col: 1}, budget())).toEqual({cell: {row: 500004, col: 1}, formula: "=Data!B500007+$Z$20"});
  expect(readPivotFormulaProgram(program, {row: 1048571, col: 1}, budget())).toEqual({cell: {row: 1048575, col: 1}, formula: "=#REF!+$Z$20"});
  expect(program.transforms).toHaveLength(1);
});
it("owns its formula basis and enforces replay budgets", () => {
  const input = {...basis, formulaAnchor: {...basis.formulaAnchor}};
  const program = createPivotFormulaProgram(input, budget());
  input.formula = "=0"; input.formulaAnchor.row = 12;
  expect(program.basis.formula).toBe(basis.formula);
  expect(program.basis.formulaAnchor.row).toBe(5);
  expect(() => readPivotFormulaProgram(program, {row: 2, col: 1}, createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow("maxExpressionSteps");
});

it("keeps rename order across structural edits on the report sheet", () => {
  let program = createPivotFormulaProgram({...basis, formula: "=Report!B6+Data!$A$1"}, budget());
  program = extendPivotFormulaProgram(program, report, "row", new AxisSplice("insert", 30, 3, 2), budget());
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: "report", oldName: "Report", newName: "Renamed"}, budget());
  program = extendPivotFormulaProgram(program, {id: "report", name: "Renamed"}, "row", new AxisSplice("insert", 32, 5, 1), budget());
  expect(readPivotFormulaProgram(program, {row: 2, col: 1}, budget())).toEqual({cell: {row: 9, col: 1}, formula: "=Renamed!B10+Data!$A$1"});
});
it("invalidates deleted references permanently while preserving table and workbook renames", () => {
  let program = createPivotFormulaProgram({...basis, formula: "=Data!$A$1+Sales[Amount]+Book!Rate"}, budget());
  program = transformPivotFormulaReferences(program, {kind: "deleteSheet", sheetId: "data", sheetName: "Data"}, budget());
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: "report", oldName: "Report", newName: "Data"}, budget());
  program = transformPivotFormulaReferences(program, {kind: "renameTable", oldName: "Sales", newName: "Revenue"}, budget());
  program = transformPivotFormulaReferences(program, {kind: "renameWorkbook", oldName: "Book", newName: "Ledger"}, budget());
  expect(readPivotFormulaProgram(program, {row: 2, col: 1}, budget()).formula).toBe("=#REF!+Revenue[Amount]+Ledger!Rate");
  expect(() => transformPivotFormulaReferences(program, {kind: "deleteSheet", sheetId: "report", sheetName: "Data"}, budget())).toThrow("deleted host");
});

it("moves formula callers across sheets and applies later edits to their current host", () => {
  const original = createPivotFormulaProgram({...basis, formula: "=B6+$Z$20+Report!$A$1"}, budget());
  const moved = movePivotFormulaProgram(original, {host: data, anchor: {row: 1, col: 3}}, budget());
  expect(readPivotFormulaProgram(moved, {row: 2, col: 1}, budget())).toEqual({cell: {row: 3, col: 4}, formula: "=E4+$Z$20+Report!$A$1"});
  const edited = extendPivotFormulaProgram(moved, data, "row", new AxisSplice("insert", 30, 0, 2), budget());
  expect(readPivotFormulaProgram(edited, {row: 2, col: 1}, budget())).toEqual({cell: {row: 5, col: 4}, formula: "=E6+$Z$22+Report!$A$1"});
  expect(getPivotFormulaProgramPlacement(edited, budget())).toEqual({host: data, anchor: {row: 3, col: 3}});
  const removed = transformPivotFormulaReferences(edited, {kind: "deleteSheet", sheetId: "report", sheetName: "Report"}, budget());
  expect(readPivotFormulaProgram(removed, {row: 2, col: 1}, budget()).formula).toBe("=E6+$Z$22+#REF!");
  expect(() => transformPivotFormulaReferences(removed, {kind: "deleteSheet", sheetId: "data", sheetName: "Data"}, budget())).toThrow("deleted host");
  expect(movePivotFormulaProgram(edited, {host: data, anchor: {row: 3, col: 3}}, budget())).toBe(edited);
  expect(original.transforms).toEqual([]);
});
