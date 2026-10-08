import { expect, it, vi } from "vitest";
import { createPivotFormulaProgram, extendPivotFormulaProgram, movePivotFormulaProgram, transformPivotFormulaReferences, readPivotFormulaProgram } from "../features/pivot-formula-program";
import { decodeDocumentPivotFormulaProgram } from "../features/document-pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const owner = {sheetId: "new", sheetName: "New", anchor: {row: 2, col: 3}};
function saved() {
  const host = {id: "old", name: "Old"};
  let program = createPivotFormulaProgram({formula: "=B2+Old!$A$1", formulaAnchor: {row: 1, col: 1}, reportAnchor: {row: 0, col: 0}, host}, budget());
  program = extendPivotFormulaProgram(program, host, "row", new AxisSplice("insert", 10, 0, 2), budget());
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: "old", oldName: "Old", newName: "Renamed"}, budget());
  program = movePivotFormulaProgram(program, {host: {id: "new", name: "New"}, anchor: owner.anchor}, budget());
  program = transformPivotFormulaReferences(program, {kind: "deleteSheet", sheetId: "old", sheetName: "Renamed"}, budget());
  return JSON.parse(JSON.stringify(program));
}
it("round-trips ordered Pivot formula history and validates its final owner", () => {
  const input = saved(), decoded = decodeDocumentPivotFormulaProgram(input, owner, budget());
  expect(readPivotFormulaProgram(decoded, {row: 1, col: 1}, budget())).toEqual({cell: {row: 3, col: 4}, formula: "=E4+#REF!"});
  expect(decoded).toEqual(input);
  input.basis.formula = "=0";
  expect(decoded.basis.formula).toBe("=B2+Old!$A$1");
  expect(() => decodeDocumentPivotFormulaProgram(saved(), {...owner, sheetId: "old"}, budget())).toThrow("owner");
  expect(() => decodeDocumentPivotFormulaProgram(saved(), {...owner, anchor: {row: 1, col: 3}}, budget())).toThrow("owner");
});
it("rejects malformed history and retained deleted hosts", () => {
  const wrong = saved(); wrong.transforms[1].oldName = "Wrong";
  expect(() => decodeDocumentPivotFormulaProgram(wrong, owner, budget())).toThrow("history");
  const deleted = saved(); deleted.transforms.push({kind: "deleteSheet", sheetId: "new", sheetName: "New"});
  expect(() => decodeDocumentPivotFormulaProgram(deleted, owner, budget())).toThrow("deleted host");
  const splice = saved(); splice.transforms[0].splice.count = 0;
  expect(() => decodeDocumentPivotFormulaProgram(splice, owner, budget())).toThrow("splice");
});
it("rejects accessor entries without invoking them and charges history decoding", () => {
  const input = saved(), getter = vi.fn();
  Object.defineProperty(input.transforms, "0", {get: getter});
  expect(() => decodeDocumentPivotFormulaProgram(input, owner, budget())).toThrow("entry");
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentPivotFormulaProgram(saved(), owner, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
