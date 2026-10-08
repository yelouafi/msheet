import {expect, it} from "vitest";
import {ReadIndexEditor, intersectingReads, updateReadIndex, type ReadIndex, type ReadIndexTree} from "../internal/read-index";
import {ownData} from "../internal/owned-data";
import type {CalculationDependencies} from "../model/calculation-dependencies";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACK as logical} from "@msheet/formula-pack-logical";

const trace = (row: number, col: number, sheet = "S") => ownData({values: [{sheet, top: row, bottom: row + 2, left: col, right: col + 1}],
  inputs: [{sheet: "T", top: row, bottom: row, left: col, right: col}], occupancy: [], functions: [], tables: [], names: [], visibility: []} satisfies CalculationDependencies);
function finish(editor: ReadIndexEditor) {const plan = editor.planFinish(); let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
function entries(index: ReadIndex) {return Object.fromEntries(Object.entries(index).map(([sheet, root]) => [sheet,
  [...intersectingReads(root, {sheet, top: 0, bottom: Number.MAX_SAFE_INTEGER, left: 0, right: Number.MAX_SAFE_INTEGER})]]));}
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
