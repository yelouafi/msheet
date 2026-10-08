import { expect, it, vi } from "vitest";
import { decodeDocumentSlicer } from "../features/document-slicer";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const sources = {s: {fieldIds: ["date", "region"]}}, pivots = {p: {sourceId: "s"}, q: {sourceId: "s"}, foreign: {sourceId: "other"}};
const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const input = () => ({sourceId: "s", fieldId: "date", pivotTableIds: ["q", "p"]});
const decode = (value: unknown) => decodeDocumentSlicer(value, sources, pivots, budget());

it("preserves connection order and the distinction between absent and empty selections", () => {
  const value = input(), decoded = decode(value); value.pivotTableIds.reverse();
  expect(decoded.pivotTableIds).toEqual(["q", "p"]);
  expect(decoded).not.toHaveProperty("selectedMemberKeys");
  expect(decode({...input(), selectedMemberKeys: []})).toHaveProperty("selectedMemberKeys", []);
  expect(decode({...input(), selectedMemberKeys: ["string:7:Retired", "blank"]}).selectedMemberKeys).toEqual(["string:7:Retired", "blank"]);
  expect(Object.isFrozen(decoded.pivotTableIds)).toBe(true);
});

it("preserves timeline presentation without inventing defaults", () => {
  for (const level of ["year", "quarter", "month", "day"]) {
    expect(decode({...input(), presentation: "timeline", timelineLevel: level}).timelineLevel).toBe(level);
  }
  expect(decode({...input(), presentation: "timeline"})).not.toHaveProperty("timelineLevel");
});

it("rejects invalid connections, fields, variants and duplicate selections", () => {
  for (const patch of [{sourceId: "missing"}, {fieldId: "missing"}, {pivotTableIds: []}, {pivotTableIds: ["missing"]},
    {pivotTableIds: ["foreign"]}, {pivotTableIds: ["p", "p"]}, {presentation: "grid"}, {timelineLevel: "month"},
    {presentation: "timeline", timelineLevel: "week"}, {selectedMemberKeys: ["blank", "blank"]}, {selectedMemberKeys: [null]}, {extra: true}]) {
    expect(() => decode({...input(), ...patch})).toThrow(TypeError);
  }
});

it("rejects sparse/accessor lists and exhausted shared budgets", () => {
  const getter = vi.fn(() => "p"), list = ["q"]; Object.defineProperty(list, "0", {get: getter});
  expect(() => decode({...input(), pivotTableIds: list})).toThrow(TypeError); expect(getter).not.toHaveBeenCalled();
  expect(() => decode({...input(), selectedMemberKeys: new Array(1)})).toThrow(TypeError);
  for (const options of [{maxMaterializedCells: 1}, {maxCellReads: 1}, {maxDependencyEdges: 1}]) {
    expect(() => decodeDocumentSlicer(input(), sources, pivots, budget(options))).toThrow("Calculation limit");
  }
});
