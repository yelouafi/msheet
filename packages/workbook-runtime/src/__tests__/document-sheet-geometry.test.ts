import { expect, it, vi } from "vitest";
import { decodeDocumentAxisMap, decodeDocumentMerges } from "../features/document-sheet-geometry";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = (options = {}) => createCalculationBudget(resolveCalculationLimits(options));
const grid = {rows: 100, cols: 100};
const range = (row: number, col: number, endRow: number, endCol: number) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("preserves sparse dimension precision, zero-size overrides and explicit visibility values", () => {
  expect(decodeDocumentAxisMap({0: 0, 99: 12.25}, 100, "dimension", budget())).toEqual({0: 0, 99: 12.25});
  expect(decodeDocumentAxisMap({0: false, 99: true}, 100, "visibility", budget())).toEqual({0: false, 99: true});
});

it.each([{"01": 1}, {"-0": 1}, {"1.5": 1}, {100: 1}, {0: -1}, {0: Infinity}, {0: "1"}].map(input => ({input})))(
  "rejects malformed dimension maps: $input", ({input}) => expect(() => decodeDocumentAxisMap(input, 100, "dimension", budget())).toThrow(TypeError),
);

it("owns adjacent canonical merges without walking their covered cells", () => {
  const input = {"0,0": range(0, 0, 98, 49), "0,50": range(0, 50, 98, 99)};
  const output = decodeDocumentMerges(input, grid, budget({maxMaterializedCells: 2, maxDependencyEdges: 5}));
  input["0,0"].end.row = 1;
  expect(output["0,0"].end.row).toBe(98);
  expect(Object.isFrozen(output["0,0"].end)).toBe(true);
});

it.each([
  {"0,0": range(0, 0, 2, 2), "1,1": range(1, 1, 3, 3)},
  {"0,0": range(1, 1, 2, 2)}, {"0,0": range(0, 0, 0, 0)},
  {"2,2": range(2, 2, 0, 0)}, {"0,0": range(0, 0, 100, 1)},
].map(input => ({input})))("rejects invalid merge ownership: $input", ({input}) => {
  expect(() => decodeDocumentMerges(input, grid, budget())).toThrow(TypeError);
});

it("rejects accessors and resource exhaustion without changing caller geometry", () => {
  const input = {}, getter = vi.fn(() => 10);
  Object.defineProperty(input, "0", {get: getter});
  expect(() => decodeDocumentAxisMap(input, 100, "dimension", budget())).toThrow(TypeError);
  expect(getter).not.toHaveBeenCalled();
  expect(() => decodeDocumentAxisMap({0: 1, 1: 2}, 100, "dimension", budget({maxMaterializedCells: 1}))).toThrow("maxMaterializedCells");
  const merges = {"0,0": range(0, 0, 2, 2), "0,3": range(0, 3, 2, 5), "0,6": range(0, 6, 2, 8)};
  expect(() => decodeDocumentMerges(merges, grid, budget({maxDependencyEdges: 1}))).toThrow("maxDependencyEdges");
  expect(decodeDocumentMerges(merges, grid, budget())).toEqual(merges);
});

it("matches an independent occupied-cell oracle across varied merge arrangements", () => {
  let seed = 91;
  const next = (max: number) => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return seed % max;};
  for (let attempt = 0; attempt < 60; attempt++) {
    const input: Record<string, ReturnType<typeof range>> = {};
    for (let index = 0; index < 8; index++) {
      const row = next(12), col = next(12);
      input[`${row},${col}`] = range(row, col, row + next(3), col + 1 + next(3));
    }
    const occupied = new Set<string>();
    let overlap = false;
    for (const merge of Object.values(input)) for (let row = merge.start.row; row <= merge.end.row; row++) {
      for (let col = merge.start.col; col <= merge.end.col; col++) {
        const key = `${row},${col}`;
        overlap ||= occupied.has(key); occupied.add(key);
      }
    }
    if (overlap) expect(() => decodeDocumentMerges(input, grid, budget())).toThrow("overlap");
    else expect(decodeDocumentMerges(input, grid, budget())).toEqual(input);
  }
});
