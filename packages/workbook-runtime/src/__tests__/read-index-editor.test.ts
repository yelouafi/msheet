import {dependencyTraceSegments} from "../internal/dependency-trace";
import {verifyReadIndex as verify} from "./read-index-assertions";
import {expect, it} from "vitest";
import {ReadIndexEditor, InitialReadIndexBuilder, readIndexPages, intersectingReads, updateReadIndex, type ReadIndex} from "../internal/read-index";
import {ownData} from "../internal/owned-data";
import type {CalculationDependencies} from "../model/calculation-dependencies";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";

const trace = (row: number, col: number, sheet = "S") => ownData({values: [{sheet, top: row, bottom: row + 2, left: col, right: col + 1}],
  inputs: [{sheet: "T", top: row, bottom: row, left: col, right: col}], occupancy: [], functions: [], tables: [], names: [], visibility: []} satisfies CalculationDependencies);
function finish(editor: ReadIndexEditor) {const plan = editor.planFinish(); let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
function entries(index: ReadIndex) {return Object.fromEntries(Object.entries(index).map(([sheet, root]) => [sheet,
  [...intersectingReads(root, {sheet, top: 0, bottom: Number.MAX_SAFE_INTEGER, left: 0, right: Number.MAX_SAFE_INTEGER})]]));}

it("matches persistent point edits and brute-force queries across mixed trace batches and retained snapshots", () => {
  let index: ReadIndex = ownData({}), seed = 42;
  const owners = new Map<number, ReturnType<typeof trace>>(), retained: {index: ReadIndex; entries: ReturnType<typeof entries>}[] = [];
  for (let batch = 0; batch < 12; batch++) {
    const editor = new ReadIndexEditor(index); let expected = index;
    for (let step = 0; step < 150; step++) {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      const id = seed % 200, before = owners.get(id);
      const after = seed % 7 === 0 ? undefined : trace(seed % 400, (seed >>> 12) % 40);
      const owner = {sheetId: id % 2 ? "owner-1" : "owner-2", row: id, col: 2 ** 35};
      editor.update(owner, before, after); expected = updateReadIndex(expected, owner, before, after);
      if (after) owners.set(id, after); else owners.delete(id);
    }
    const before = entries(index); index = finish(editor);
    expect(entries(index)).toEqual(entries(expected));
    for (const root of Object.values(index)) verify(root);
    for (let top = 0; top < 400; top += 17) {
      const query = {sheet: "S", top, bottom: top + 10, left: 5, right: 9};
      const expected = [...owners].filter(([, reads]) => reads.values.some(range => range.top <= query.bottom && range.bottom >= query.top && range.left <= query.right && range.right >= query.left)).map(([id]) => id).sort((a,b) => a-b);
      expect([...intersectingReads(index.S, query)].map(entry => entry.owner.row).sort((a,b) => a-b)).toEqual(expected);
    }
    retained.push({index, entries: entries(index)});
    if (batch === 0) expect(before).toEqual({});
  }
  for (const version of retained) expect(entries(version.index)).toEqual(version.entries);
});

it("retains untouched roots, no-op identity and captured owners while closing and abandoning publication", () => {
  const before = trace(1, 1), other = trace(9, 9, "OTHER"), owner = {sheetId: "owner", row: 1, col: 0};
  const base = updateReadIndex(updateReadIndex({}, owner, undefined, before), {...owner, row: 9}, undefined, other);
  const original = entries(base), editor = new ReadIndexEditor(base);
  const metadata = ownData({...before, functions: [{id: "custom", volatile: true}]});
  editor.update(owner, before, metadata);
  expect(finish(editor)).toBe(base);
  const changed = new ReadIndexEditor(base);
  changed.update(owner, before, trace(3, 3)); owner.row = 999;
  const result = finish(changed);
  expect(result.OTHER).toBe(base.OTHER);
  expect([...intersectingReads(result.S, {sheet: "S", top: 3, bottom: 3, left: 3, right: 3})][0].owner.row).toBe(1);
  expect(entries(base)).toEqual(original);
  expect(() => changed.update(owner, undefined, before)).toThrow("closed");
  expect(() => changed.planFinish()).toThrow("closed");
  const abandoned = new ReadIndexEditor(base);
  for(let row=0;row<500;row++)abandoned.update({...owner,row}, undefined, trace(row,0));
  const plan = abandoned.planFinish();
  expect(plan.next().done).toBe(false); plan.return(base);
  expect(entries(base)).toEqual(original);
});

it("tracks the selected IF branch through later edits, undo and native reload", async () => {
  const options = {formulaFunctionPacks: [logical]}, runtime = createWorkbookRuntime(options, error => {throw error;});
  const write = async (col: number, input: string) => {
    const result = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col, input}]});
    expect(result.status).toBe("committed");
    if(result.status !== "committed") throw Error("Write rejected");
    return result.commit.history;
  };
  const value = () => runtime.snapshot().cell("sheet-1", {row: 0, col: 4})?.value;
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: ["1", "3", "3", "=IF(A1,B1,C1)", "=D1+1"].map((input, col) => ({row: 0, col, input}))});
    const selector = await write(0, "0");
    const switched = runtime.snapshot().document();
    const inactive = await write(1, "20");
    expect(value()).toEqual({kind: "number", value: 4});
    expect(runtime.snapshot().document().results.formulaEvaluations).toEqual(switched.results.formulaEvaluations);
    const active = await write(2, "7");
    expect(value()).toEqual({kind: "number", value: 8});
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), options, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(document);
        await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 2, input: "8"}]});
        expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 4})?.value).toEqual({kind: "number", value: 9});
      } finally {loaded.runtime.dispose();}
    }
    expect((await runtime.restore(active, "undo")).status).toBe("committed");
    expect(value()).toEqual({kind: "number", value: 4});
    expect((await runtime.restore(inactive, "undo")).status).toBe("committed");
    expect((await runtime.restore(selector, "undo")).status).toBe("committed");
    await write(1, "5");
    expect(value()).toEqual({kind: "number", value: 6});
  } finally {runtime.dispose();}
});

it("splits leaf and branch roots, rebalances underflow and collapses back to a leaf without changing retained pages", () => {
  const count = 16384, owner = {sheetId: "owner", row: 0, col: 0};
  const ranges = Array.from({length: count}, (_, row) => ({sheet: "S", top: row * 2, bottom: row * 2, left: row % 3, right: row % 3}));
  const before = ownData({values: ranges, inputs: [], occupancy: [], tables: [], functions: [], names: [], visibility: []});
  const builder = new InitialReadIndexBuilder({}); builder.update(owner, undefined, before);
  const initial = finishPlan(builder.planFinish()); verify(initial.S);
  expect(Math.max(...[...readIndexPages(initial.S)].map(page => page.depth))).toBe(1);
  const added = ownData({...before, values: [{sheet: "S", top: count * 2, bottom: count * 2, left: 0, right: 0}]}), addedOwner = {...owner, row: 1};
  const editor = new ReadIndexEditor(initial); editor.update(addedOwner, undefined, added); const expanded = finish(editor); verify(expanded.S);
  const oldPages = new Set([...readIndexPages(initial.S)].map(page => page.page));
  const changed = [...readIndexPages(expanded.S)].filter(page => !oldPages.has(page.page));
  expect(changed).toHaveLength(5);
  expect(Math.max(...[...readIndexPages(expanded.S)].map(page => page.depth))).toBe(2);
  const shortened = ownData({...before, values: [ranges[0], ranges[4], ranges[400]]});
  const remove = new ReadIndexEditor(expanded); remove.update(owner, before, shortened); const collapsed = finish(remove); verify(collapsed.S);
  expect([...readIndexPages(collapsed.S)]).toHaveLength(1);
  expect([...intersectingReads(collapsed.S, {sheet: "S", top: 0, bottom: count * 2, left: 0, right: 2})].map(value => value.top)).toEqual([0, 8, 800, count * 2]);
  expect([...intersectingReads(initial.S, {sheet: "S", top: 0, bottom: count * 2, left: 0, right: 2})]).toHaveLength(count);
  expect([...intersectingReads(expanded.S, {sheet: "S", top: count * 2, bottom: count * 2, left: 0, right: 0})]).toHaveLength(1);
  const empty = new ReadIndexEditor(collapsed); empty.update(owner, shortened, undefined); empty.update(addedOwner, added, undefined); expect(finish(empty)).toEqual({});
});

it("seals exact bounds after repeated first-locator replacement, splits and merges", () => {
  const baseOwner = {sheetId: "base", row: 0, col: 0}, switchedOwner = {sheetId: "switch", row: 0, col: 0};
  const dependency = (values: {sheet: string; top: number; bottom: number; left: number; right: number}[]) =>
    ownData({values, inputs: [], occupancy: [], functions: [], tables: [], names: [], visibility: []} satisfies CalculationDependencies);
  const baseRanges = Array.from({length: 255}, (_, offset) => ({sheet: "S", top: 100 + offset, bottom: 100 + offset, left: 3, right: 3}));
  const baseTrace = dependency(baseRanges), builder = new InitialReadIndexBuilder({});
  builder.update(baseOwner, undefined, baseTrace);
  const initial = finishPlan(builder.planFinish()), retained = [{index: initial, rows: baseRanges.map(range => range.top)}];
  expect([...readIndexPages(initial.S)]).toHaveLength(1);

  let index = initial, previous: ReturnType<typeof dependency> | undefined;
  for (const distant of [9000, 10000, 9000, 10000]) {
    // The row-zero locator keeps its comparator key but moves to a new trace segment.
    const next = dependency([
      {sheet: "S", top: 0, bottom: 0, left: 0, right: 0},
      {sheet: "S", top: distant, bottom: distant, left: 9, right: 9},
    ]);
    const obsolete = previous && new Set(dependencyTraceSegments(previous).map(value => value.segment));
    const editor = new ReadIndexEditor(index); editor.update(switchedOwner, previous, next); index = finish(editor);
    verify(index.S);
    expect([...readIndexPages(index.S)][0].bounds).toEqual({top: 0, bottom: distant, left: 0, right: 9});
    expect([...readIndexPages(index.S)].filter(page => page.leaf)).toHaveLength(2);
    expect([...intersectingReads(index.S, {sheet: "S", top: 0, bottom: distant, left: 0, right: 9})].map(entry => entry.top))
      .toEqual([0, ...baseRanges.map(range => range.top), distant]);
    expect([...intersectingReads(index.S, {sheet: "S", top: 0, bottom: 0, left: 0, right: 0})].map(entry => entry.owner.sheetId))
      .toEqual(["switch"]);
    if (obsolete) for (const page of readIndexPages(index.S)) for (const segment of page.segmentTokens) expect(obsolete.has(segment)).toBe(false);
    retained.push({index, rows: [0, ...baseRanges.map(range => range.top), distant]});
    previous = next;
  }

  const trimmed = dependency(baseRanges.slice(0, 126)), remove = new ReadIndexEditor(index);
  remove.update(baseOwner, baseTrace, trimmed); index = finish(remove); verify(index.S);
  expect([...readIndexPages(index.S)]).toHaveLength(1);
  const final = new ReadIndexEditor(index); final.update(switchedOwner, previous, undefined); index = finish(final); verify(index.S);
  expect([...readIndexPages(index.S)][0].bounds).toEqual({top: 100, bottom: 225, left: 3, right: 3});
  expect([...intersectingReads(index.S, {sheet: "S", top: 0, bottom: 10000, left: 0, right: 9})].map(entry => entry.top))
    .toEqual(baseRanges.slice(0, 126).map(range => range.top));
  for (const snapshot of retained) expect([...intersectingReads(snapshot.index.S, {sheet: "S", top: 0, bottom: 10000, left: 0, right: 9})].map(entry => entry.top))
    .toEqual(snapshot.rows);
});

it("prunes row tails and disjoint columns while returning inclusive intersections of every kind", () => {
  const builder = new InitialReadIndexBuilder({}), owner = {sheetId: "other-sheet", row: Number.MAX_SAFE_INTEGER, col: 2 ** 35};
  const values = Array.from({length: 4096}, (_, row) => ({sheet: "UNRESOLVED", top: row, bottom: row + 2, left: row % 2 ? 100 : 0, right: row % 2 ? 101 : 1}));
  const before = ownData({values, inputs: [values[4094]], occupancy: [values[4094]], functions: [], tables: [], names: [], visibility: []});
  builder.update(owner, undefined, before); const index = finishPlan(builder.planFinish()); let visits = 0;
  const hits = [...intersectingReads(index.UNRESOLVED, {sheet: "UNRESOLVED", top: 4096, bottom: 4096, left: 1, right: 1}, () => visits++)];
  expect(hits.map(hit => hit.kind).sort()).toEqual(["inputs", "occupancy", "values"]); expect(hits.map(hit => hit.owner)).toEqual([owner, owner, owner]);
  expect(visits).toBeLessThan(25);
  expect([...intersectingReads(index.UNRESOLVED, {sheet: "UNRESOLVED", top: 0, bottom: 4096, left: 50, right: 99})]).toEqual([]);
});

function finishPlan(plan: Generator<void, ReadIndex>): ReadIndex {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("retargets repeated same-owner replacements across target roots and preserves roots for independently copied metadata-only traces", () => {
  const owner = {sheetId: "owner", row: Number.MAX_SAFE_INTEGER, col: 2 ** 35};
  const reads = (other: number, occupied: number) => ownData({values: [
    {sheet: "S", top: 0, bottom: 0, left: 0, right: 0}, {sheet: "T", top: other, bottom: other, left: 1, right: 1}],
  inputs: [{sheet: "S", top: 0, bottom: 0, left: 0, right: 0}],
  occupancy: [{sheet: "UNRESOLVED", top: occupied, bottom: occupied, left: 2, right: 2}], functions: [], tables: [], names: [], visibility: []});
  const before = reads(2, 3), first = reads(5, 3), last = reads(8, 11);
  const base = updateReadIndex({}, owner, undefined, before), original = entries(base), editor = new ReadIndexEditor(base);
  editor.update(owner, before, first); editor.update(owner, first, last); const index = finish(editor);
  const expectedSegments = new Set(dependencyTraceSegments(last).map(value => value.segment));
  expect(expectedSegments.size).toBe(1);
  expect(Object.keys(index).sort()).toEqual(["S", "T", "UNRESOLVED"]);
  for (const root of Object.values(index)) {
    verify(root);
    for (const page of readIndexPages(root)) for (const segment of page.segmentTokens) expect(expectedSegments.has(segment)).toBe(true);
  }
  expect([...intersectingReads(index.S, {sheet: "S", top: 0, bottom: 0, left: 0, right: 0})].map(value => value.kind).sort()).toEqual(["inputs", "values"]);
  expect([...intersectingReads(index.T, {sheet: "T", top: 8, bottom: 8, left: 1, right: 1})].map(value => value.owner)).toEqual([owner]);
  expect([...intersectingReads(index.UNRESOLVED, {sheet: "UNRESOLVED", top: 11, bottom: 11, left: 2, right: 2})].map(value => value.kind)).toEqual(["occupancy"]);
  expect(entries(base)).toEqual(original);
  const copied = ownData({...JSON.parse(JSON.stringify(last)) as typeof last, functions: [{id: "custom", volatile: true}]});
  expect(updateReadIndex(index, owner, last, copied)).toBe(index);
});
