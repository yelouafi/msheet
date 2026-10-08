import { expect, it, vi } from "vitest";
import { areWorksheetOutlineGroupsValid, isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import { decodeDocumentOutline } from "../features/document-outline";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const group = (id: string, start: number, end: number, collapsed = false) => ({id, start, end, collapsed});

it("retains input order and collapsed semantics for nested and disjoint groups", () => {
  const input = [group("child", 2, 3, true), group("later", 10, 12), group("parent", 0, 8)];
  const result = decodeDocumentOutline(input, 20, budget());
  expect(result).toEqual(input);
  input[0].collapsed = false;
  expect(result[0].collapsed).toBe(true);
  expect(Object.isFrozen(result[0])).toBe(true);
  expect(isWorksheetOutlineIndexHidden(result, 2)).toBe(true);
  expect(isWorksheetOutlineIndexHidden(result, 4)).toBe(false);
});

it.each([
  [group("a", 0, 4), group("b", 2, 7)],
  [group("a", 0, 4), group("b", 0, 4)],
  [group("a", 0, 1), group("a", 3, 4)],
  [group("a", -1, 2)], [group("a", 0, 20)], [group("a", 4, 2)],
  [group("", 0, 2)], [group("a", 0.5, 2)], new Array(1),
].map(input => ({input})))("rejects invalid outline ownership: $input", ({input}) => {
  expect(() => decodeDocumentOutline(input, 20, budget())).toThrow(TypeError);
});

it("matches the existing domain pairwise oracle across varied interval families", () => {
  let seed = 7;
  const next = (max: number) => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % max;};
  for (let attempt = 0; attempt < 100; attempt++) {
    const input = Array.from({length: 1 + next(12)}, (_, index) => {
      const start = next(20); return group(String(index), start, start + next(20 - start), next(2) === 1);
    });
    if (areWorksheetOutlineGroupsValid(input, 20)) expect(decodeDocumentOutline(input, 20, budget())).toEqual(input);
    else expect(() => decodeDocumentOutline(input, 20, budget())).toThrow(TypeError);
  }
});

it("validates a large nested outline with bounded comparison work", () => {
  const input = Array.from({length: 1000}, (_, index) => group(String(index), index, 2000 - index));
  expect(decodeDocumentOutline(input, 3000, budget({maxDependencyEdges: 5000}))).toEqual(input);
});

it("rejects accessors and exhausted budgets without changing the supplied collection", () => {
  const input = [group("a", 0, 4)], getter = vi.fn(() => true);
  Object.defineProperty(input[0], "collapsed", {get: getter});
  expect(() => decodeDocumentOutline(input, 20, budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  const groups = [group("a", 0, 4), group("b", 1, 2)];
  expect(() => decodeDocumentOutline(groups, 20, budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
  expect(() => decodeDocumentOutline(groups, 20, budget({maxDependencyEdges: 1}))).toThrow("maxDependencyEdges");
  expect(decodeDocumentOutline(groups, 20, budget())).toEqual(groups);
});
