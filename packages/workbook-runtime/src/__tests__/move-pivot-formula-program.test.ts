import {expect, it, vi} from "vitest";
import {createPivotFormulaProgram, movePivotFormulaReferences, readPivotFormulaProgram,
  readPivotThresholdFormulaProgram, getPivotFormulaProgramPlacement, transformPivotFormulaReferences,
  movePivotFormulaProgram} from "../features/pivot-formula-program";
import {decodeDocumentPivotFormulaProgram} from "../features/document-pivot-formula-program";
import {copySheetPivotFormulaProgram} from "../features/sheet-copy-pivot-formula";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "report", name: "Report"};
const anchor = {row: 4, col: 4};
const move = {kind: "move" as const, relocate: false as const,
  sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, targetStart: {row: 5, col: 2},
  nameScope: {sourceSheetId: "data", sourceSheetName: "Data", targetSheetId: "target", targetSheetName: "Target",
    sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null}};
const original = (formula = "=Data!A1+$Z$9") => createPivotFormulaProgram({formula, formulaAnchor: anchor, reportAnchor: anchor, host}, budget());
it("moves dependent references per generated offset while retaining report and threshold coordinates", () => {
  const initial = original(), moved = movePivotFormulaReferences(initial, move, budget());
  expect(readPivotFormulaProgram(moved, {row: 0, col: 0}, budget())).toEqual({cell: anchor, formula: "=Target!C6+$Z$9"});
  expect(readPivotFormulaProgram(moved, {row: 1, col: 0}, budget()).formula).toBe("=Target!C7+$Z$9");
  expect(readPivotFormulaProgram(moved, {row: 2, col: 0}, budget()).formula).toBe("=Data!A3+$Z$9");
  expect(readPivotThresholdFormulaProgram(moved, budget())).toEqual({cell: anchor, formula: "=Target!C6+$Z$9"});
  expect(getPivotFormulaProgramPlacement(moved, budget())).toEqual({host, anchor});
  expect(initial.transforms).toEqual([]);
  const decoded = decodeDocumentPivotFormulaProgram(JSON.parse(JSON.stringify(moved)), {sheetId: host.id, sheetName: host.name, anchor}, budget());
  expect(decoded).toEqual(moved);
  expect(readPivotFormulaProgram(decoded, {row: 1, col: 0}, budget()).formula).toBe("=Target!C7+$Z$9");
});
it("keeps move, rename, report movement, and deletion in chronological order", () => {
  let program = movePivotFormulaReferences(original(), move, budget());
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: "target", oldName: "Target", newName: "Renamed"}, budget());
  program = movePivotFormulaProgram(program, {host, anchor: {row: 5, col: 4}}, budget());
  expect(readPivotFormulaProgram(program, {row: 0, col: 0}, budget()).formula).toBe("=Renamed!C7+$Z$9");
  expect(readPivotThresholdFormulaProgram(program, budget()).formula).toBe("=Renamed!C6+$Z$9");
  program = transformPivotFormulaReferences(program, {kind: "deleteSheet", sheetId: "target", sheetName: "Renamed"}, budget());
  expect(readPivotFormulaProgram(program, {row: 0, col: 0}, budget()).formula).toBe("=#REF!+$Z$9");
});
it("copies historical move owner identities before the final copied-sheet rename", () => {
  const localMove = {...move, nameScope: {...move.nameScope, sourceSheetId: host.id, sourceSheetName: host.name}};
  const moved = movePivotFormulaReferences(original("=A1+Report!A1"), localMove, budget());
  const copied = copySheetPivotFormulaProgram(moved, {source: host, target: {id: "copy", name: "Copy"}, tables: [], pivotIds: {}}, budget());
  expect(copied.transforms[0]).toMatchObject({nameScope: {sourceSheetId: "copy", sourceSheetName: "Report"}});
  const decoded = decodeDocumentPivotFormulaProgram(JSON.parse(JSON.stringify(copied)), {sheetId: "copy", sheetName: "Copy", anchor}, budget());
  expect(readPivotFormulaProgram(decoded, {row: 0, col: 0}, budget()).formula).toBe("=Target!C6+Target!C6");
});
it("rejects relocating generated callers, accessors, partial references, and exhausted work", () => {
  const initial = original(), moved = movePivotFormulaReferences(initial, move, budget());
  const input = JSON.parse(JSON.stringify(moved)); input.transforms[0].relocate = true;
  expect(() => decodeDocumentPivotFormulaProgram(input, {sheetId: host.id, sheetName: host.name, anchor}, budget())).toThrow("cannot relocate");
  const getter = vi.fn(); Object.defineProperty(input.transforms[0], "relocate", {get: getter});
  expect(() => decodeDocumentPivotFormulaProgram(input, {sheetId: host.id, sheetName: host.name, anchor}, budget())).toThrow();
  expect(getter).not.toHaveBeenCalled();
  const partial = movePivotFormulaReferences(original("=SUM(Data!A1:A3)"), move, budget());
  expect(() => readPivotFormulaProgram(partial, {row: 0, col: 0}, budget())).toThrow();
  expect(() => movePivotFormulaReferences(initial, move, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
  expect(initial.transforms).toEqual([]);
});
