import {expect, it} from "vitest";
import {InitialReadIndexBuilder, ReadIndexEditor, intersectingReads, type ReadIndex, type ReadIndexEntry, type ReadIndexTree} from "../internal/read-index";
import {ownData} from "../internal/owned-data";
import type {CalculationDependencies, CalculationRangeRead} from "../model/calculation-dependencies";

function reads(values: CalculationRangeRead[] = [], inputs: CalculationRangeRead[] = [], occupancy: CalculationRangeRead[] = []): CalculationDependencies {
  return {values, inputs, occupancy, visibility: [], names: [], tables: [], functions: []};
}
function finish(plan: Generator<void, ReadIndex>) {
  let step = plan.next(), pauses = 0;
  while (!step.done) {pauses++; step = plan.next();}
  return {index: step.value, pauses};
}
const identity = (entry: ReadIndexEntry) => JSON.stringify([entry.sheet, entry.top, entry.left, entry.bottom, entry.right,
  entry.owner.sheetId, entry.owner.row, entry.owner.col, entry.kind]);
function query(index: ReadIndex, range: CalculationRangeRead) {
  return [...intersectingReads(index[range.sheet] ?? null, range)].map(identity).sort();
}
function verify(root: ReadIndexTree): number {
  if (!root) return 0;
  const left = verify(root.left), right = verify(root.right);
  expect(Math.abs(left - right)).toBeLessThanOrEqual(1);
  expect(root.height).toBe(1 + Math.max(left, right));
  expect(root.maximumBottom).toBe(Math.max(root.entry.bottom, root.left?.maximumBottom ?? -Infinity, root.right?.maximumBottom ?? -Infinity));
  expect(root.minimumLeft).toBe(Math.min(root.entry.left, root.left?.minimumLeft ?? Infinity, root.right?.minimumLeft ?? Infinity));
  expect(root.maximumRight).toBe(Math.max(root.entry.right, root.left?.maximumRight ?? -Infinity, root.right?.maximumRight ?? -Infinity));
  expect(Object.isFrozen(root)).toBe(true); expect(Object.isFrozen(root.entry)).toBe(true); expect(Object.isFrozen(root.entry.owner)).toBe(true);
  return root.height;
}

it("keeps owners, sheets and read kinds distinct while collapsing duplicate traces and capturing caller data", () => {
  const builder = new InitialReadIndexBuilder({});
  const range = {sheet: "S", top: 1, bottom: 4, left: 2, right: 9}, owner = {sheetId: "owner-1", row: 7, col: 8};
  builder.update(owner, undefined, reads([range, {...range}], [range], [range]));
  builder.update({...owner, sheetId: "owner-2"}, undefined, reads([range]));
  builder.update({...owner, row: 8}, undefined, reads([{...range, sheet: "OTHER"}]));
  range.bottom = 999; owner.row = 999;
  const {index} = finish(builder.planFinish());
  expect(Object.keys(index).sort()).toEqual(["OTHER", "S"]);
  const entries = [...intersectingReads(index.S, {sheet: "S", top: 4, bottom: 4, left: 9, right: 9})];
  expect(entries).toHaveLength(4);
  expect(entries.map(entry => [entry.owner.sheetId, entry.owner.row, entry.kind]).sort()).toEqual([
    ["owner-1", 7, "inputs"], ["owner-1", 7, "occupancy"], ["owner-1", 7, "values"], ["owner-2", 7, "values"],
  ]);
  expect(query(index, {sheet: "S", top: 5, bottom: 998, left: 2, right: 9})).toEqual([]);
  expect([...intersectingReads(index.OTHER, {sheet: "OTHER", top: 1, bottom: 4, left: 2, right: 9})].map(entry => entry.owner.row)).toEqual([8]);
  for (const root of Object.values(index)) verify(root);
});

it("matches ordinary index edits and an independent rectangle oracle across unsorted overlapping traces", () => {
  const builder = new InitialReadIndexBuilder({}), ordinary = new ReadIndexEditor({}), expected: ReadIndexEntry[] = [];
  let seed = 123;
  for (let id = 0; id < 400; id++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const owner = {sheetId: id % 2 ? "A" : "B", row: id, col: 2 ** 35};
    const range = {sheet: id % 3 ? "S" : "T", top: seed % 100, bottom: seed % 100 + seed % 13, left: seed % 37, right: seed % 37 + seed % 7};
    const trace = reads([range, range], [{...range, left: 0}], [{...range, top: 0}]);
    builder.update(owner, undefined, trace); ordinary.update(owner, undefined, trace);
    expected.push({...range, owner, kind: "values"}, {...range, left: 0, owner, kind: "inputs"}, {...range, top: 0, owner, kind: "occupancy"});
  }
  const actual = finish(builder.planFinish()), reference = finish(ordinary.planFinish()).index;
  expect(actual.pauses).toBeGreaterThan(20);
  for (const root of Object.values(actual.index)) verify(root);
  for (const sheet of ["S", "T"]) for (let top = 0; top < 110; top += 7) for (let left = 0; left < 45; left += 9) {
    const range = {sheet, top, bottom: top + 5, left, right: left + 4};
    const matching = expected.filter(entry => entry.sheet === sheet && entry.top <= range.bottom && entry.bottom >= range.top && entry.left <= range.right && entry.right >= range.left).map(identity).sort();
    expect(query(actual.index, range)).toEqual(matching);
    expect(query(actual.index, range)).toEqual(query(reference, range));
  }
  const all = {sheet: "S", top: 0, bottom: Number.MAX_SAFE_INTEGER, left: 0, right: Number.MAX_SAFE_INTEGER};
  expect(query(actual.index, all)).toHaveLength(798);
});

it("supports later ordinary replacement, removal and insertion while retaining the balanced base", () => {
  const builder = new InitialReadIndexBuilder({}), traces: CalculationDependencies[] = [];
  for (let row = 0; row < 300; row++) {
    const range = {sheet: "S", top: row, bottom: row, left: row % 7, right: row % 7};
    const trace = reads([range]); traces.push(trace); builder.update({sheetId: "owner", row, col: 0}, undefined, trace);
  }
  const base = finish(builder.planFinish()).index, old = {sheet: "S", top: 0, bottom: 300, left: 0, right: 10};
  const retained = query(base, old), editor = new ReadIndexEditor(base);
  editor.update({sheetId: "owner", row: 3, col: 0}, traces[3], undefined);
  editor.update({sheetId: "owner", row: 4, col: 0}, traces[4], reads([{sheet: "S", top: 500, bottom: 500, left: 1, right: 1}]));
  editor.update({sheetId: "owner", row: Number.MAX_SAFE_INTEGER, col: 2 ** 32}, undefined,
    reads([{sheet: "S", top: Number.MAX_SAFE_INTEGER, bottom: Number.MAX_SAFE_INTEGER, left: 2 ** 32, right: 2 ** 32}]));
  const next = finish(editor.planFinish()).index;
  expect(query(next, old)).toHaveLength(298); expect(query(base, old)).toEqual(retained);
  expect([...intersectingReads(next.S, {sheet: "S", top: 500, bottom: 500, left: 1, right: 1})].map(entry => entry.owner.row)).toEqual([4]);
  expect([...intersectingReads(next.S, {sheet: "S", top: Number.MAX_SAFE_INTEGER, bottom: Number.MAX_SAFE_INTEGER, left: 2 ** 32, right: 2 ** 32})].map(entry => entry.owner)).toEqual([
    {sheetId: "owner", row: Number.MAX_SAFE_INTEGER, col: 2 ** 32},
  ]);
  verify(next.S); verify(base.S);
});

it("preserves an empty base's identity and refuses previous traces or writes after closure", () => {
  const base = ownData({EMPTY: null}), builder = new InitialReadIndexBuilder(base), owner = {sheetId: "owner", row: 0, col: 0};
  builder.update(owner, undefined, undefined); builder.update(owner, undefined, reads());
  expect(() => builder.update(owner, reads(), reads())).toThrow("absent previous traces");
  const plan = builder.planFinish();
  expect(() => builder.update(owner, undefined, reads())).toThrow("closed"); expect(() => builder.planFinish()).toThrow("closed");
  expect(finish(plan).index).toBe(base);
  builder.discard(); builder.discard();
});
