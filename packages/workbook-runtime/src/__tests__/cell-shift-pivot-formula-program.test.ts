import { expect, it } from "vitest";
import { CellShift } from "../internal/cell-shift";
import { AxisSplice } from "../internal/axis-splice";
import { createPivotFormulaProgram, extendCellShiftPivotFormulaProgram, extendPivotFormulaProgram,
  readPivotFormulaProgram, readPivotThresholdFormulaProgram, getPivotFormulaProgramPlacement,
  transformPivotFormulaReferences, movePivotFormulaProgram } from "../features/pivot-formula-program";
import { decodeDocumentPivotFormulaProgram } from "../features/document-pivot-formula-program";
import { copySheetPivotFormulaProgram } from "../features/sheet-copy-pivot-formula";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "r", name: "Report"}, foreign = {id: "d", name: "Data"};
const basis = {formula: "=Report!$B$9+Data!$B$9", formulaAnchor: {row: 4, col: 1}, reportAnchor: {row: 4, col: 1}, host};

it("keeps generated offsets attached to the report even beyond the historical shift lane", () => {
  const initial = createPivotFormulaProgram(basis, budget());
  const shifted = extendCellShiftPivotFormulaProgram(initial, host, new CellShift("insert", "row", 30, 0, 2, 1, 2), budget());
  expect(readPivotFormulaProgram(shifted, {row: 100000000, col: 100}, budget())).toEqual({
    cell: {row: 100000006, col: 101}, formula: "=Report!$B$11+Data!$B$9"});
  expect(getPivotFormulaProgramPlacement(shifted, budget())).toEqual({host, anchor: {row: 6, col: 1}});
  const other = extendCellShiftPivotFormulaProgram(shifted, foreign, new CellShift("delete", "row", 30, 8, 1, 1, 1), budget());
  expect(readPivotFormulaProgram(other, {row: 0, col: 0}, budget()).formula).toBe("=Report!$B$11+#REF!");
  expect(initial.transforms).toEqual([]);
});

it("replays cell shifts, whole-axis edits, renames, copies and report moves in order after decoding", () => {
  let program = extendCellShiftPivotFormulaProgram(createPivotFormulaProgram(basis, budget()), host,
    new CellShift("insert", "col", 30, 0, 2, 4, 15), budget());
  program = extendPivotFormulaProgram(program, host, "row", new AxisSplice("insert", 30, 0, 1), budget());
  program = transformPivotFormulaReferences(program, {kind: "renameSheet", sheetId: host.id, oldName: host.name, newName: "Renamed"}, budget());
  const copied = copySheetPivotFormulaProgram(program, {source: {id: host.id, name: "Renamed"}, target: {id: "copy", name: "Copy"}, tables: [], pivotIds: {}}, budget());
  const decoded = decodeDocumentPivotFormulaProgram(JSON.parse(JSON.stringify(copied)), {sheetId: "copy", sheetName: "Copy", anchor: {row: 5, col: 3}}, budget());
  expect(readPivotFormulaProgram(decoded, {row: 2, col: 1}, budget())).toEqual({cell: {row: 7, col: 4}, formula: "=Copy!$D$10+Data!$B$9"});
  const moved = movePivotFormulaProgram(decoded, {host: foreign, anchor: {row: 0, col: 0}}, budget());
  const again = extendCellShiftPivotFormulaProgram(moved, foreign, new CellShift("delete", "col", 30, 1, 1, 8, 8), budget());
  expect(readPivotFormulaProgram(again, {row: 2, col: 1}, budget())).toEqual({cell: {row: 2, col: 1}, formula: "=Copy!$D$10+#REF!"});
});

it("tracks threshold bases independently and rejects removed report origins or overflow", () => {
  const initial = createPivotFormulaProgram({...basis, formulaAnchor: {row: 1, col: 1}}, budget());
  const shifted = extendCellShiftPivotFormulaProgram(initial, host, new CellShift("delete", "row", 30, 1, 1, 1, 2), budget());
  expect(readPivotThresholdFormulaProgram(shifted, budget())).toEqual({cell: {row: 1, col: 1}, formula: "=Report!$B$8+Data!$B$9"});
  expect(getPivotFormulaProgramPlacement(shifted, budget()).anchor).toEqual({row: 3, col: 1});
  const removed = extendCellShiftPivotFormulaProgram(initial, host, new CellShift("delete", "row", 30, 0, 30, 1, 2), budget());
  expect(() => getPivotFormulaProgramPlacement(removed, budget())).toThrow("coordinate");
  const clipped = extendCellShiftPivotFormulaProgram(createPivotFormulaProgram({...basis, formulaAnchor: {row: 29, col: 1}}, budget()), host,
    new CellShift("insert", "row", 30, 0, 1, 1, 2), budget());
  expect(() => readPivotThresholdFormulaProgram(clipped, budget())).toThrow("coordinate");
});

it("rejects malformed plain-data lanes, mismatched owners and exhausted work without invoking accessors", () => {
  const program = extendCellShiftPivotFormulaProgram(createPivotFormulaProgram(basis, budget()), host, new CellShift("insert", "row", 30, 0, 1, 1, 2), budget());
  const owner = {sheetId: host.id, sheetName: host.name, anchor: {row: 5, col: 1}}, plain = () => JSON.parse(JSON.stringify(program));
  expect(decodeDocumentPivotFormulaProgram(plain(), owner, budget())).toEqual(program);
  for (const lane of [{start: -1, end: 2}, {start: 3, end: 2}, {start: 1.5, end: 2}]) {
    const bad = plain(); bad.transforms[0].lane = lane;
    expect(() => decodeDocumentPivotFormulaProgram(bad, owner, budget())).toThrow();
  }
  const generated = plain(); generated.transforms[0].generatedRegions = [];
  expect(() => decodeDocumentPivotFormulaProgram(generated, owner, budget())).toThrow("lane");
  expect(() => decodeDocumentPivotFormulaProgram(plain(), {...owner, anchor: basis.reportAnchor}, budget())).toThrow("placement");
  let calls = 0; const accessor = plain(); Object.defineProperty(accessor.transforms[0].lane, "start", {get() {calls++; return 1;}});
  expect(() => decodeDocumentPivotFormulaProgram(accessor, owner, budget())).toThrow(); expect(calls).toBe(0);
  expect(() => readPivotFormulaProgram(program, {row: 0, col: 0}, budget({maxExpressionSteps: 1}))).toThrow("Calculation limit");
});
