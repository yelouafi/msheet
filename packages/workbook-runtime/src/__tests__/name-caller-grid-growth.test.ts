import { expect, it } from "vitest";
import { translateFormulaReferences } from "@msheet/formula-language";
import { growNameCallerBindings } from "../features/name-caller-grid-growth";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { renameStructuralFormulaBindings, readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { NameFormulaBinding } from "../model/name-formula-binding";
import type { Immutable } from "../internal/owned-data";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const name = ownData({name: "Relative", sheetId: "data", start: {row: 0, col: 0}, end: {row: 0, col: 0},
  scope: {kind: "worksheet" as const, sheetId: "data"}, refersTo: "=A6+Report!$B$7"});
const callers = [{id: "data", name: "Data", gridRows: 20, gridCols: 10}, {id: "report", name: "Report", gridRows: 20, gridCols: 10}];
function fixture() {
  return prepareStructuralNameBindings(name, callers, callers[1], "row", new AxisSplice("insert", 20, 5, 1), budget());
}
function resolve(owner: Immutable<NameFormulaBinding>, row: number, col: number) {
  const bindings = owner.bindings.filter(binding => row >= binding.range.start.row && row <= binding.range.end.row
    && col >= binding.range.start.col && col <= binding.range.end.col);
  expect(bindings).toHaveLength(1);
  return readStructuralFormulaBinding(bindings[0], {row, col}, budget());
}
it("grows rows and columns with exact edge inheritance and no reference movement", () => {
  const owners = fixture(), original = owners[1];
  const grown = growNameCallerBindings(original, {rows: 21, cols: 10}, {rows: 24, cols: 13}, budget());
  for (let row = 0; row < 24; row++) for (let col = 0; col < 13; col++) {
    const donorRow = Math.min(row, 20), donorCol = Math.min(col, 9);
    expect(resolve(grown, row, col)).toBe(translateFormulaReferences(resolve(original, donorRow, donorCol), row - donorRow, col - donorCol));
  }
  expect(decodeDocumentNameBindings([owners[0], grown], name, {data: callers[0], report: {...callers[1], gridRows: 24, gridCols: 13}}, budget())).toEqual([owners[0], grown]);
  expect(grown.bindings.slice(0, original.bindings.length)).toEqual(original.bindings);
  expect(growNameCallerBindings(original, {rows: 21, cols: 10}, {rows: 21, cols: 10}, budget())).toBe(original);
});
it("retains renamed references through enormous compact growth", () => {
  const original = fixture()[1];
  const renamed = ownData({...original, bindings: renameStructuralFormulaBindings(original.bindings, "report", "Report", "Renamed", budget())});
  const grown = growNameCallerBindings(renamed, {rows: 21, cols: 10}, {rows: 100000000, cols: 100000000}, budget());
  expect(grown.bindings.length).toBeLessThan(20);
  expect(resolve(grown, 99999999, 0)).toBe("=A100000004+Renamed!$B$8");
  expect(resolve(renamed, 20, 0)).toBe("=A25+Renamed!$B$8");
});
it("rejects shrinkage and incomplete or duplicate original coverage", () => {
  const original = fixture()[1];
  expect(() => growNameCallerBindings(original, {rows: 21, cols: 10}, {rows: 20, cols: 10}, budget())).toThrow("grid growth");
  for (const bindings of [original.bindings.slice(1), [...original.bindings, original.bindings[0]]]) {
    expect(() => growNameCallerBindings({...original, bindings}, {rows: 21, cols: 10}, {rows: 22, cols: 10}, budget())).toThrow();
  }
});
