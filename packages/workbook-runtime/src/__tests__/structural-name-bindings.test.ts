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
  expect(initial.find(owner => owner.callerSheetId === "report")!.bindings).toHaveLength(1);
  expect(initial.find(owner => owner.callerSheetId === "report")!.bindings.every(binding => binding.transforms.length === 1)).toBe(true);
  expect(() => extendStructuralNameBindings([initial[0], initial[0]], sheets.report, "row", new AxisSplice("insert", 20, 5, 1), budget())).toThrow("Duplicate");
});
it("keeps enormous caller coverage compact and fails invalid ownership", () => {
  const large = callers.map(caller => ({...caller, gridRows: 500000}));
  const result = prepareStructuralNameBindings(name, large, sheets.data, "row", new AxisSplice("insert", 500000, 5, 1), budget());
  expect(result.reduce((sum, owner) => sum + owner.bindings.length, 0)).toBeLessThan(20);
  expect(() => prepareStructuralNameBindings(name, [callers[1]], sheets.data, "row", new AxisSplice("insert", 20, 5, 1), budget())).toThrow("reference worksheet");
});

it.each(["row", "col"] as const)("fills newly vacant %s boundaries from surviving caller histories", axis => {
  const size = axis === "row" ? 20 : 10;
  for (const kind of ["insert", "delete"] as const) {
    const splice = new AxisSplice(kind, size, 0, 2);
    const owners = prepareStructuralNameBindings(name, callers, sheets.report, axis, splice, budget());
    const report = owners.find(owner => owner.callerSheetId === "report")!;
    const sourceIndex = kind === "insert" ? 2 : size - 3;
    const start = kind === "insert" ? 0 : size - 2;
    const resolve = (point: {row: number; col: number}) => {
      const matching = report.bindings.filter(binding => binding.range.start.row <= point.row && binding.range.end.row >= point.row
        && binding.range.start.col <= point.col && binding.range.end.col >= point.col);
      expect(matching).toHaveLength(1);
      return readStructuralFormulaBinding(matching[0], point, budget());
    };
    const donor = {row: 3, col: 3, [axis]: sourceIndex};
    const formula = resolve(donor);
    for (let vacant = start; vacant < start + 2; vacant++) {
      const point = {...donor, [axis]: vacant};
      expect(resolve(point)).toBe(translateFormulaReferences(formula, point.row - donor.row, point.col - donor.col));
    }
    expect(decodeDocumentNameBindings(JSON.parse(JSON.stringify(owners)), name, sheets, budget())).toEqual(owners);
  }
});
it("inherits boundary programs after sheet renames without resurrecting old qualifiers", () => {
  const initial = prepareStructuralNameBindings(name, callers, sheets.report, "row", new AxisSplice("insert", 20, 5, 1), budget());
  const renamed = initial.map(owner => ({...owner, bindings: renameStructuralFormulaBindings(owner.bindings, "report", "Report", "Renamed", budget())}));
  const next = extendStructuralNameBindings(renamed, {id: "report", name: "Renamed"}, "row", new AxisSplice("delete", 20, 5, 2), budget());
  const owner = next.find(owner => owner.callerSheetId === "report")!;
  const point = {row: 19, col: 0};
  const binding = owner.bindings.find(binding => binding.range.start.row <= point.row && binding.range.end.row >= point.row)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=A26+Renamed!$B$6");
  expect(decodeDocumentNameBindings(next, name, {data: callers[0], report: {...callers[1], name: "Renamed", gridRows: 20}}, budget())).toEqual(next);
});

it("retains complete reloadable named caller coverage through oversized fixed-axis edits", () => {
  const small = callers.map(caller => ({...caller, gridRows: 4, gridCols: 4}));
  const smallSheets = Object.fromEntries(small.map(sheet => [sheet.id, sheet]));
  for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const)
    for (const index of [0, 1, 3]) for (const count of [1, 3, 4, 6]) {
      const owners = prepareStructuralNameBindings(name, small, smallSheets.report, axis, new AxisSplice(kind, 4, index, count), budget());
      decodeDocumentNameBindings(JSON.parse(JSON.stringify(owners)), name, smallSheets, budget());
      for (const owner of owners) for (let row = 0; row < 4; row++) for (let col = 0; col < 4; col++) {
        const matches = owner.bindings.filter(binding => row >= binding.range.start.row && row <= binding.range.end.row
          && col >= binding.range.start.col && col <= binding.range.end.col);
        expect(matches).toHaveLength(1);
        expect(() => readStructuralFormulaBinding(matches[0], {row, col}, budget())).not.toThrow();
      }
    }
});

it("rejects forged retained-donor programs without bypassing structural displacement checks", () => {
  const owners = prepareStructuralNameBindings(name, callers, sheets.report, "row", new AxisSplice("delete", 20, 0, 20), budget());
  const saved = () => JSON.parse(JSON.stringify(owners));
  for (const mutation of [
    (step: any) => {step.retainNameDonor = false;},
    (step: any) => {step.splice.count = 1;},
    (step: any) => {step.sourceStart = 1;},
    (step: any) => {step.lane = {start: 0, end: 9};},
    (step: any) => {step.target.id = "data";},
  ]) {
    const invalid = saved();
    const report = invalid.find((owner: any) => owner.callerSheetId === "report");
    mutation(report.bindings[0].transforms.find((step: any) => step.retainNameDonor));
    expect(() => decodeDocumentNameBindings(invalid, name, sheets, budget())).toThrow("retained name donor");
  }
  const shifted = saved();
  const report = shifted.find((owner: any) => owner.callerSheetId === "report");
  report.bindings[0].transforms.at(-1).sourceIndex = 1;
  expect(() => decodeDocumentNameBindings(shifted, name, sheets, budget())).toThrow("retained name donor coverage");
});

it("keeps deleted named references broken while beyond-grid caller references survive later edits", () => {
  const initial = prepareStructuralNameBindings(name, callers, sheets.data, "row", new AxisSplice("delete", 20, 0, 20), budget());
  const next = extendStructuralNameBindings(initial, sheets.data, "col", new AxisSplice("insert", 10, 1, 2), budget());
  const renamed = next.map(owner => ({...owner, bindings: renameStructuralFormulaBindings(owner.bindings, "data", "Data", "Renamed", budget())}));
  const restored = decodeDocumentNameBindings(JSON.parse(JSON.stringify(renamed)), name, {...sheets, data: {...sheets.data, name: "Renamed"}}, budget());
  expect(restored).toHaveLength(2);
  for (const owner of restored) for (const point of [{row: 0, col: 0}, {row: 19, col: 9}]) {
    const binding = owner.bindings.find(binding => point.row >= binding.range.start.row && point.row <= binding.range.end.row
      && point.col >= binding.range.start.col && point.col <= binding.range.end.col)!;
    expect(readStructuralFormulaBinding(binding, point, budget())).toBe(owner.callerSheetId === "report" && point.row === 19 ? "=L5+Report!$B$7" : "=#REF!+Report!$B$7");
  }
});
