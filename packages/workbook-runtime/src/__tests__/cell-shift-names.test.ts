import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import type { AuthoredName } from "../model/workbook";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftNames } from "../features/cell-shift-names";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { rewriteCellShiftFormulaReferences } from "../features/cell-shift-formula-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const sheets = {data: {id: "data", name: "Data", gridRows: 8, gridCols: 8}, report: {id: "report", name: "Report", gridRows: 8, gridCols: 8}};
const name: AuthoredName = {name: "Relative", sheetId: "data", start: {row: 0, col: 0}, end: {row: 0, col: 0},
  baseCell: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: "data"}, refersTo: "=A3+Report!$B$7"};
function read(value: AuthoredName, caller: string, cell: {row: number; col: number}) {
  const bindings = value.formulaBindings!.find(owner => owner.callerSheetId === caller)!.bindings.filter(binding =>
    cell.row >= binding.range.start.row && cell.row <= binding.range.end.row && cell.col >= binding.range.start.col && cell.col <= binding.range.end.col);
  expect(bindings).toHaveLength(1);
  return readStructuralFormulaBinding(bindings[0], cell, budget());
}

it("preserves every surviving caller and fully covers new boundary callers for both axes and scopes", () => {
  for (const scope of [name.scope, {kind: "workbook" as const}]) for (const targetId of ["data", "report"] as const)
    for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const)
      for (const index of [0, 3, 7]) for (const count of new Set([1, 8 - index])) {
        const input = {...name, scope}, shift = new CellShift(kind, axis, 8, index, count, 1, 3);
        const next = prepareCellShiftNames({Relative: input}, sheets, targetId, shift, budget()).Relative;
        expect(decodeDocumentNameBindings(JSON.parse(JSON.stringify(next.formulaBindings)), next, sheets, budget())).toEqual(next.formulaBindings);
        for (const caller of Object.values(sheets)) for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++) {
          const cell = {row, col}, destination = caller.id === targetId ? shift.mapCoordinate(cell) : cell;
          if (destination) {
            const initial = translateFormulaReferences(input.refersTo!, row, col);
            const expected = rewriteCellShiftFormulaReferences(initial, scope?.kind === "worksheet" ? "Data" : caller.name, sheets[targetId].name, shift, budget());
            expect(read(next, caller.id, destination)).toBe(expected);
          }
        }
      }
});

it("inherits resolved tail history and leading boundaries without reviving deleted references", () => {
  const input = {...name, refersTo: "=Data!$B$7+A1"};
  const deleted = prepareCellShiftNames({Relative: input}, sheets, "data", new CellShift("delete", "row", 8, 6, 1, 1, 3), budget()).Relative;
  expect(read(deleted, "data", {row: 7, col: 1})).toBe("=#REF!+B8");
  const inserted = prepareCellShiftNames({Relative: deleted}, sheets, "data", new CellShift("insert", "row", 8, 0, 1, 1, 3), budget()).Relative;
  expect(read(inserted, "data", {row: 0, col: 1})).toBe("=#REF!+B1");
  expect(decodeDocumentNameBindings(inserted.formulaBindings, inserted, sheets, budget())).toEqual(inserted.formulaBindings);
});

it("detects relative lane membership even when the edited axis is absolute and preserves reference tombstones", () => {
  const relative = {...name, refersTo: "=Data!A$5"};
  const next = prepareCellShiftNames({Relative: relative}, sheets, "data", new CellShift("delete", "row", 8, 2, 1, 1, 1), budget()).Relative;
  expect(read(next, "report", {row: 0, col: 0})).toBe("=Data!A$5");
  expect(read(next, "report", {row: 0, col: 1})).toBe("=Data!B$4");
  const rectangular = {...name, refersTo: undefined, baseCell: undefined, start: {row: 2, col: 1}, end: {row: 2, col: 1}};
  const removed = prepareCellShiftNames({Area: rectangular}, sheets, "data", new CellShift("delete", "row", 8, 2, 1, 1, 1), budget()).Area;
  expect(removed.referenceError).toBe("#REF!");
  expect(prepareCellShiftNames({Area: removed}, sheets, "data", new CellShift("insert", "row", 8, 2, 1, 1, 1), budget()).Area).toBe(removed);
});

it("keeps large caller grids bounded and rejects exhausted preparation without mutation", () => {
  const large = {...sheets, data: {...sheets.data, gridRows: 1000000000}};
  const next = prepareCellShiftNames({Relative: name}, large, "data", new CellShift("delete", "row", 1000000000, 2, 1, 1, 2), budget()).Relative;
  expect(next.formulaBindings!.reduce((sum, owner) => sum + owner.bindings.length, 0)).toBeLessThan(20);
  expect(() => prepareCellShiftNames({Relative: name}, sheets, "data", new CellShift("insert", "row", 8, 0, 1, 1, 2),
    budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(name.formulaBindings).toBeUndefined();
});
