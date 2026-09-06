import { expect, it, vi } from "vitest";
import type { NamedRange } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralNameBindings } from "../features/structural-name-bindings";
import { decodeDocumentNameBindings } from "../features/document-name-bindings";
import { readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const name = ownData<NamedRange>({name: "Relative", sheetId: "data", start: {row: 0, col: 0}, end: {row: 0, col: 0},
  scope: {kind: "worksheet", sheetId: "data"}, refersTo: "=A6"});
const callers = [{id: "data", name: "Data", gridRows: 20, gridCols: 10}, {id: "report", name: "Report", gridRows: 20, gridCols: 10}];
const sheets = {data: {...callers[0], gridRows: 21}, report: callers[1]};
function saved() { return JSON.parse(JSON.stringify(prepareStructuralNameBindings(name, callers, callers[0], "row", new AxisSplice("insert", 20, 5, 1), budget()))); }
it("round-trips complete caller coverage and resolves historical formula instances", () => {
  const input = saved(), decoded = decodeDocumentNameBindings(input, name, sheets, budget());
  const point = {row: 10, col: 0}, report = decoded.find(owner => owner.callerSheetId === "report")!;
  const binding = report.bindings.find(item => item.range.start.row <= 10 && item.range.end.row >= 10)!;
  expect(readStructuralFormulaBinding(binding, point, budget())).toBe("=A17");
  input[1].bindings[0].basis.formula = "=0";
  expect(binding.basis.formula).toBe("=A6"); expect(Object.isFrozen(decoded)).toBe(true);
});
it("rejects missing coverage, duplicate callers and forged reference ownership", () => {
  expect(() => decodeDocumentNameBindings(saved().slice(1), name, sheets, budget())).toThrow("caller ownership");
  const duplicate = saved(); duplicate[1] = duplicate[0];
  expect(() => decodeDocumentNameBindings(duplicate, name, sheets, budget())).toThrow("caller owner");
  const missing = saved(); missing[0].bindings.pop();
  expect(() => decodeDocumentNameBindings(missing, name, sheets, budget())).toThrow("coverage");
  for (const field of ["referenceHost"] as const) {
    const wrong = saved();
    wrong[1].bindings[0].basis[field] = {id: "report", name: "Report"};
    expect(() => decodeDocumentNameBindings(wrong, name, sheets, budget())).toThrow("basis disagrees");
  }
});
it("rejects accessors without invoking them and validates retained sheet history", () => {
  const input = saved(), getter = vi.fn();
  Object.defineProperty(input, "0", {get: getter});
  expect(() => decodeDocumentNameBindings(input, name, sheets, budget())).toThrow("binding entry");
  expect(getter).not.toHaveBeenCalled();
  const wrong = saved(); wrong[1].bindings[0].basis.referenceHost.name = "Wrong";
  expect(() => decodeDocumentNameBindings(wrong, name, sheets, budget())).toThrow("sheet history");
});
