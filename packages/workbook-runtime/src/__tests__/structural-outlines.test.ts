import { expect, it } from "vitest";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralOutlines } from "../features/structural-outlines";
import { decodeDocumentOutline } from "../features/document-outline";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("coalesces identical surviving ancestors independently of input order and retains collapse state", () => {
  const parent = {id: "parent", start: 0, end: 5, collapsed: false};
  const child = {id: "child", start: 2, end: 5, collapsed: true};
  for (const groups of [[parent, child], [child, parent]]) {
    const current = ownData(groups);
    const result = prepareStructuralOutlines(current, new AxisSplice("delete", 10, 0, 2), budget());
    expect(result).toEqual([{id: "parent", start: 0, end: 3, collapsed: true}]);
    expect(decodeDocumentOutline(result, 8, budget())).toEqual(result);
    expect(current).toEqual(groups);
    expect(current.find(group => group.id === "parent")?.collapsed).toBe(false);
  }
});

it("shifts and expands groups, removes deleted groups, and preserves unaffected identity", () => {
  const groups = ownData([{id: "a", start: 1, end: 5, collapsed: true}, {id: "b", start: 2, end: 3, collapsed: false}, {id: "c", start: 7, end: 8, collapsed: false}]);
  const inserted = prepareStructuralOutlines(groups, new AxisSplice("insert", 10, 3, 2), budget());
  expect(inserted).toEqual([{id: "a", start: 1, end: 7, collapsed: true}, {id: "b", start: 2, end: 5, collapsed: false}, {id: "c", start: 9, end: 10, collapsed: false}]);
  expect(prepareStructuralOutlines(inserted, new AxisSplice("delete", 12, 3, 2), budget())).toEqual(groups);
  expect(prepareStructuralOutlines(groups, new AxisSplice("delete", 10, 2, 2), budget()).map(group => group.id)).toEqual(["a", "c"]);
  expect(prepareStructuralOutlines(groups, new AxisSplice("insert", 10, 10, 2), budget())).toBe(groups);
});

it("rejects invalid nesting and budget exhaustion without changing the original family", () => {
  const groups = ownData([{id: "a", start: 0, end: 100_000_000, collapsed: false}]);
  const splice = new AxisSplice("insert", 100_000_001, 1, 1);
  expect(prepareStructuralOutlines(groups, splice, budget()).at(0)?.end).toBe(100_000_001);
  expect(() => prepareStructuralOutlines(groups, splice, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(() => prepareStructuralOutlines([...groups, {id: "b", start: 0, end: 100_000_000, collapsed: true}], splice, budget())).toThrow("strict nesting");
  expect(groups[0].end).toBe(100_000_000);
});
