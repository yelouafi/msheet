import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import type { NamedRange } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralNameBindings, extendStructuralNameBindings } from "../features/structural-name-bindings";
import { projectStructuralNameInstance } from "../features/structural-name-instance";
import { renameStructuralFormulaBindings, readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const callers = [{id: "data", name: "Data", gridRows: 20, gridCols: 10}, {id: "report", name: "Report", gridRows: 20, gridCols: 10}];
const sheets = Object.fromEntries(callers.map(sheet => [sheet.id, sheet]));
const name = ownData<NamedRange>({name: "Relative", sheetId: "data", start: {row: 0, col: 0}, end: {row: 0, col: 0},
  baseCell: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: "data"}, refersTo: "=A6+Report!$B$7"});
it.each(["data", "report"])("matches individual caller projections for edits on %s", targetId => {
  const target = sheets[targetId], splice = new AxisSplice("delete", 20, 5, 2);
  const owners = prepareStructuralNameBindings(name, callers, target, "row", splice, budget());
  for (const caller of callers) for (let row = 0; row < 20; row++) {
    const expected = projectStructuralNameInstance(name, {sheetId: caller.id, cell: {row, col: 0}}, sheets, targetId, "row", splice, budget());
    if (!expected) continue;
    const binding = owners.find(owner => owner.callerSheetId === caller.id)!.bindings.find(binding => binding.range.start.row <= expected.cell.row && binding.range.end.row >= expected.cell.row)!;
    expect(readStructuralFormulaBinding(binding, expected.cell, budget())).toBe(expected.formula);
  }
});
it("retains independent caller histories through edits on both sheets", () => {
  const initial = prepareStructuralNameBindings(name, callers, sheets.data, "row", new AxisSplice("insert", 20, 5, 1), budget());
  const next = extendStructuralNameBindings(initial, sheets.report, "row", new AxisSplice("insert", 20, 5, 2), budget());
  const report = next.find(owner => owner.callerSheetId === "report")!;
  const point = {row: 12, col: 0}, binding = report.bindings.find(binding => binding.range.start.row <= 12 && binding.range.end.row >= 12)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=A17+Report!$B$9");
  expect(initial.find(owner => owner.callerSheetId === "report")!.bindings.every(binding => binding.transforms.length === 1)).toBe(true);
  expect(() => extendStructuralNameBindings([initial[0], initial[0]], sheets.report, "row", new AxisSplice("insert", 20, 5, 1), budget())).toThrow("Duplicate");
});
it("keeps enormous caller coverage compact and fails invalid ownership", () => {
  const large = callers.map(caller => ({...caller, gridRows: 100000000}));
  const result = prepareStructuralNameBindings(name, large, sheets.data, "row", new AxisSplice("insert", 100000000, 5, 1), budget());
  expect(result.reduce((sum, owner) => sum + owner.bindings.length, 0)).toBeLessThan(20);
  expect(() => prepareStructuralNameBindings(name, [callers[1]], sheets.data, "row", new AxisSplice("insert", 20, 5, 1), budget())).toThrow("reference worksheet");
});

it.each(["row", "col"] as const)("fills leading and trailing %s insertions from surviving caller histories", axis => {
  const size = axis === "row" ? 20 : 10;
  for (const index of [0, size]) {
    const splice = new AxisSplice("insert", size, index, 2);
    const owners = prepareStructuralNameBindings(name, callers, sheets.report, axis, splice, budget());
    const report = owners.find(owner => owner.callerSheetId === "report")!;
    const sourceIndex = index === 0 ? 2 : size - 1;
    const resolve = (point: {row: number; col: number}) => {
      const matching = report.bindings.filter(binding => binding.range.start.row <= point.row && binding.range.end.row >= point.row
        && binding.range.start.col <= point.col && binding.range.end.col >= point.col);
      expect(matching).toHaveLength(1);
      return readStructuralFormulaBinding(matching[0], point, budget());
    };
    const donor = {row: 3, col: 3, [axis]: sourceIndex};
    const formula = resolve(donor);
    for (let inserted = index; inserted < index + 2; inserted++) {
      const point = {...donor, [axis]: inserted};
      expect(resolve(point)).toBe(translateFormulaReferences(formula, point.row - donor.row, point.col - donor.col));
    }
    const changed = callers.map(caller => caller.id === "report" ? {...caller, [axis === "row" ? "gridRows" : "gridCols"]: size + 2} : caller);
    expect(decodeDocumentNameBindings(owners, name, Object.fromEntries(changed.map(sheet => [sheet.id, sheet])), budget())).toEqual(owners);
  }
});
it("inherits boundary programs after sheet renames without resurrecting old qualifiers", () => {
  const initial = prepareStructuralNameBindings(name, callers, sheets.report, "row", new AxisSplice("insert", 20, 5, 1), budget());
  const renamed = initial.map(owner => ({...owner, bindings: renameStructuralFormulaBindings(owner.bindings, "report", "Report", "Renamed", budget())}));
  const next = extendStructuralNameBindings(renamed, {id: "report", name: "Renamed"}, "row", new AxisSplice("insert", 21, 21, 2), budget());
  const owner = next.find(owner => owner.callerSheetId === "report")!;
  const point = {row: 22, col: 0};
  const binding = owner.bindings.find(binding => binding.range.start.row <= point.row && binding.range.end.row >= point.row)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=A27+Renamed!$B$8");
  expect(decodeDocumentNameBindings(next, name, {data: callers[0], report: {...callers[1], name: "Renamed", gridRows: 23}}, budget())).toEqual(next);
});
