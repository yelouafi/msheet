import { expect, it } from "vitest";
import { insertRead, removeRead, intersectingReads, updateReadIndex, type ReadIndexEntry, type ReadIndexTree } from "../internal/read-index";
import {createDirtyFormulaSelection} from "../features/dirty-formulas";

function entry(id: number, top: number, bottom = top): ReadIndexEntry {
  return {sheet: "S", top, bottom, left: id % 5, right: id % 5 + 2, kind: "values", owner: {sheetId: "owner", row: id, col: 0}};
}
function verify(root: ReadIndexTree): number {
  if (!root) return 0;
  const left = verify(root.left), right = verify(root.right);
  expect(Math.abs(left - right)).toBeLessThanOrEqual(1);
  expect(root.height).toBe(1 + Math.max(left, right));
  expect(root.maximumBottom).toBe(Math.max(root.entry.bottom, root.left?.maximumBottom ?? -Infinity, root.right?.maximumBottom ?? -Infinity));
  expect(root.minimumLeft).toBe(Math.min(root.entry.left, root.left?.minimumLeft ?? Infinity, root.right?.minimumLeft ?? Infinity));
  expect(root.maximumRight).toBe(Math.max(root.entry.right, root.left?.maximumRight ?? -Infinity, root.right?.maximumRight ?? -Infinity));
  expect(Object.isFrozen(root)).toBe(true);
  return root.height;
}

it("matches brute-force rectangle queries through seeded insertions/deletions and retains old trees", () => {
  let root: ReadIndexTree = null;
  const expected = new Map<number, ReadIndexEntry>();
  const retained: { root: ReadIndexTree; entries: ReadIndexEntry[] }[] = [];
  let seed = 714;
  for (let step = 0; step < 500; step++) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    const id = seed % 80;
    if (expected.has(id)) { root = removeRead(root, expected.get(id)!); expected.delete(id); }
    else { const value = entry(id, seed % 101, seed % 101 + (seed >>> 8) % 40); root = insertRead(root, value); expected.set(id, value); }
    const query = {sheet: "S", top: seed % 80, bottom: seed % 80 + 12, left: 2, right: 3};
    const matching = [...expected.values()].filter(e => e.top <= query.bottom && e.bottom >= query.top && e.left <= query.right && e.right >= query.left);
    expect([...intersectingReads(root, query)].map(e => e.owner.row).sort((a,b) => a-b)).toEqual(matching.map(e => e.owner.row).sort((a,b) => a-b));
    if (step % 50 === 0) { verify(root); retained.push({root, entries: [...expected.values()]}); }
  }
  for (const version of retained) expect([...intersectingReads(version.root, {sheet: "S", top: 0, bottom: 200, left: 0, right: 10})].map(e => e.owner.row).sort((a,b) => a-b))
    .toEqual(version.entries.map(e => e.owner.row).sort((a,b) => a-b));
});

it("matches transposed mixed rectangle queries after removals", () => {
  const entries = Array.from({length: 1024}, (_, id) => ({...entry(id, id % 23, id % 23 + id % 7), left: id, right: id + id % 11}));
  const transpose = (e: ReadIndexEntry): ReadIndexEntry => ({...e, top: e.left, bottom: e.right, left: e.top, right: e.bottom});
  for (const values of [entries, entries.map(transpose)]) {
    let root: ReadIndexTree = null;
    for (const e of values) root = insertRead(root, e);
    for (const e of values.filter((_, i) => i % 3 === 0)) root = removeRead(root, e);
    verify(root);
    for (let i = 0; i < values.length; i += 17) {
      const q = values[i];
      const expected = values.filter((e, j) => j % 3 !== 0 && e.top <= q.bottom && e.bottom >= q.top && e.left <= q.right && e.right >= q.left);
      expect([...intersectingReads(root, q)].map(e => e.owner.row).sort((a,b) => a-b)).toEqual(expected.map(e => e.owner.row).sort((a,b) => a-b));
    }
  }
});

it("keeps ordered insertion balanced and no-op mutations retain identity", () => {
  let root: ReadIndexTree = null;
  for (let i = 0; i < 1000; i++) root = insertRead(root, entry(i, i));
  expect(verify(root)).toBeLessThan(15);
  expect(insertRead(root, entry(100, 100))).toBe(root);
  expect(removeRead(root, entry(2000, 2000))).toBe(root);
});

it("updates only changed read regions and preserves the index for metadata-only changes", () => {
  const reads = {visibility: [], tables: [], values: [entry(0, 0)], inputs: [], occupancy: [], names: [], functions: []};
  const owner = {sheetId: "owner", row: 0, col: 0};
  const initial = updateReadIndex({}, owner, undefined, reads);
  const metadata = {...reads, names: [{name: "RATE", qualifier: null, sheetId: "owner"}]};
  expect(updateReadIndex(initial, owner, reads, metadata)).toBe(initial);
  expect(updateReadIndex(initial, owner, reads, undefined)).toEqual({});
  expect([...intersectingReads(initial.S, entry(0, 0))]).toHaveLength(1);
});

it.each(["vertical", "horizontal"])("propagates the same 1024-formula %s chain with bounded index visits", orientation => {
  let root: ReadIndexTree = null;
  const coord = (index: number) => ({row: orientation === "vertical" ? index : 0, col: orientation === "horizontal" ? index : 0});
  for (let index = 0; index < 1024; index++) {
    const {row, col} = coord(index);
    root = insertRead(root, {sheet: "S", top: row, bottom: row, left: col, right: col, kind: "values", owner: {sheetId: "S", ...coord(index + 1)}});
  }
  let visits = 0;
  for (let index = 0; index <= 1024; index++) {
    const {row, col} = coord(index);
    const matches = [...intersectingReads(root, {sheet: "S", top: row, bottom: row, left: col, right: col}, () => visits++)];
    expect(matches.map(e => e.owner)).toEqual(index === 1024 ? [] : [{sheetId: "S", ...coord(index + 1)}]);
  }
  expect(visits).toBeLessThan(1024 * 30);
  const selection = createDirtyFormulaSelection({readIndex: {S: root}, volatileFormulas: {}, cells: {}, sheetName: () => "S"});
  selection.invalidate({sheet: "S", top: 0, bottom: 0, left: 0, right: 0}, true);
  expect(selection.dirty).toEqual(new Set(Array.from({length: 1024}, (_, index) => {
    const {row, col} = coord(index + 1); return JSON.stringify(["S", row, col]);
  })));
});
