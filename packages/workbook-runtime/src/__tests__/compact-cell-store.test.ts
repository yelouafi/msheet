import {logicalStorageData} from "./helpers/logical-storage-data";
import {expect, it} from "vitest";
import {CellEditor, equalStoredCells, hasStoredCell, planMapStoredCells, planOrderedStoredCells, readStoredCell, storedCells, storedCellsInRange, storedCellsMatching, type CellStore} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {equalData} from "../internal/equal-data";
import {detachData} from "../internal/detach-data";
import {ownData} from "../internal/owned-data";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {numericEntries, setNumeric, type NumericTree} from "../internal/numeric-tree";

function finish<T>(plan: Generator<void, T>) {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("preserves occupancy, undefined payloads and safe coordinates across block boundaries", () => {
  const rows = [0, 31, 32, 63, 64, 65, 127, 128, 1023, 1024, 2 ** 32, 2 ** 48, Number.MAX_SAFE_INTEGER - 1, Number.MAX_SAFE_INTEGER];
  const columns = [0, 16, 2 ** 32, Number.MAX_SAFE_INTEGER];
  const builder = new CellStoreBuilder<number | undefined>();
  for (const col of columns) for (const row of rows) builder.add(row, col, row === 32 ? undefined : row);
  expect(() => builder.add(32, 0, undefined)).toThrow("Duplicate");
  const cells = finish(builder.planFinish()), entries = [...storedCells(cells)];
  expect(entries).toHaveLength(56);
  for (const col of columns) for (const row of rows) {
    expect(readStoredCell(cells, row, col)).toEqual({present: true, value: row === 32 ? undefined : row});
    expect([...storedCellsInRange(cells, row, col, row, col)]).toEqual([[row, col, row === 32 ? undefined : row]]);
  }
  expect(readStoredCell(cells, 33, 0)).toEqual({present: false});
  expect(hasStoredCell(cells, 32, 0)).toBe(true);
  expect(hasStoredCell(cells, 33, 0)).toBe(false);
  expect(hasStoredCell(cells, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)).toBe(true);
  expect(hasStoredCell(null, 32, 0)).toBe(false);
  expect(() => hasStoredCell(cells, -1, 0)).toThrow(RangeError);
  expect(() => hasStoredCell(cells, 0, Number.MAX_SAFE_INTEGER + 1)).toThrow(RangeError);
  expect([...storedCellsInRange(cells, 31, 0, 64, 16)])
    .toEqual(entries.filter(([row, col]) => row >= 31 && row <= 64 && col <= 16));
  const editable = new CellStoreBuilder<number | undefined>();
  for (const [row, col, value] of entries) if (row < 1048576 && col < 16384) editable.add(row, col, value);
  const edit = new CellEditor(finish(editable.planFinish()));
  for (const row of [31, 32, 63, 64, 128]) edit.delete(row, 16);
  const result = edit.finish();
  expect(result.changes).toHaveLength(5);
  expect([...storedCells(result.cells)]).toHaveLength(15);
  expect([...storedCells(cells)]).toEqual(entries);
  const empty = new CellEditor(result.cells);
  for (const [row, col] of storedCells(result.cells)) empty.delete(row, col);
  expect(empty.finish().cells).toBeNull();
});

it("preserves generic identity and opaque roots through ownership, equality and detachment", () => {
  const payload = ownData({items: [1, 2]});
  const editor = new CellEditor<{items: readonly number[]}>(null);
  editor.set(31, 1, payload); editor.set(32, 1, payload); editor.set(64, 1, payload);
  const base = editor.finish().cells;
  const nested = ownData({cells: base, name: "retained"});
  expect(nested.cells).toBe(base);
  expect(detachData(nested).cells).toBe(base);
  expect(equalData(nested, {cells: base, name: "retained"})).toBe(true);
  const other = new CellEditor<{items: readonly number[]}>(null);
  other.set(31, 1, payload);
  const separate = other.finish().cells;
  expect(equalData(base, separate)).toBe(false);
  expect(logicalStorageData({cells: base})).toEqual({cells: [[31, 1, {items: [1, 2]}], [32, 1, {items: [1, 2]}], [64, 1, {items: [1, 2]}]]});
  expect(logicalStorageData({cells: base})).not.toEqual(logicalStorageData({cells: separate}));
  expect(equalStoredCells(base, separate, equalData)).toBe(false);
  const same = new CellEditor<{items: readonly number[]}>(null);
  same.set(64, 1, {items: [1, 2]}); same.set(32, 1, {items: [1, 2]}); same.set(31, 1, {items: [1, 2]});
  expect(equalStoredCells(base, same.finish().cells, equalData)).toBe(true);
  expect(equalStoredCells(base, base, equalData)).toBe(true);
  expect(equalStoredCells(null, base, equalData)).toBe(false);
  expect(equalData({cells: base}, {cells: separate})).toBe(false);
  expect(equalData(base, {kind: "cell-store"})).toBe(false);
  const cancel = new CellEditor(base);
  cancel.set(31, 1, {items: [99]}); cancel.set(31, 1, payload);
  cancel.delete(32, 1); cancel.set(32, 1, payload);
  cancel.set(128, 1, payload); cancel.delete(128, 1);
  const result = cancel.finish();
  expect(result.cells).toBe(base); expect(result.changes).toHaveLength(0);
  const stable = readStoredCell(result.cells, 32, 1);
  if (!stable.present) throw Error("Missing cell");
  expect(stable.value).toBe(payload);
  expect(Object.isFrozen(base)).toBe(true);
  expect(Object.keys(base!)).toEqual(["kind"]);
});

it("keeps suspended traversals and failed mapping isolated from retained versions", () => {
  const initial = new CellEditor<number>(null);
  for (let row = 0; row < 512; row++) initial.set(row, 0, row);
  const base = initial.finish().cells, saved = [...storedCells(base)];
  const held = storedCellsInRange(base, 31, 0, 128, 0);
  expect(held.next().value).toEqual([31, 0, 31]);
  const edit = new CellEditor(base); edit.set(32, 0, -1); edit.delete(63, 0); edit.finish();
  expect([...held]).toEqual(saved.filter(([row]) => row >= 32 && row <= 128));
  let visits = 0;
  const limited = storedCellsInRange(base, 0, 0, 511, 0, () => {if (++visits === 9) throw Error("budget");});
  expect(() => [...limited]).toThrow("budget"); expect(visits).toBe(9);
  expect(limited.next().done).toBe(true);
  const mapping = planMapStoredCells(base, value => {if (value === 256) throw Error("mapping"); return value * 2;});
  expect(() => finish(mapping)).toThrow("mapping");
  const abandoned = planMapStoredCells(base, value => value * 3);
  expect(abandoned.next().done).toBe(false);
  abandoned.return(null as CellStore<number>);
  expect(abandoned.next().done).toBe(true);
  expect([...storedCells(base)]).toEqual(saved);
});

it("bounds narrow queries and keeps cached predicate results specific to immutable blocks", () => {
  const initial = new CellEditor<number>(null);
  for (let row = 0; row < 4096; row++) initial.set(row, 1, row);
  const base = initial.finish().cells;
  let visits = 0;
  expect([...storedCellsInRange(base, 32, 1, 32, 1, () => visits++)]).toEqual([[32, 1, 32]]);
  expect(visits).toBeLessThan(40);
  visits = 0;
  expect([...storedCellsInRange(base, 0, 0, 4095, 0, () => visits++)]).toEqual([]);
  expect(visits).toBe(1);
  const cache = new WeakMap<object, boolean>();
  expect([...storedCellsMatching(base, value => value === -1, cache)]).toEqual([]);
  visits = 0;
  expect([...storedCellsMatching(base, value => value === -1, cache, () => visits++)]).toEqual([]);
  expect(visits).toBe(1);
  const edit = new CellEditor(base); edit.set(63, 1, -1); const next = edit.finish().cells;
  expect([...storedCellsMatching(next, value => value === -1, cache)]).toEqual([[63, 1]]);
  expect([...storedCellsMatching(base, value => value === -1, cache)]).toEqual([]);
});

it("charges occupied payloads during a cold negative predicate and leaves failed scans retryable", () => {
  const editor = new CellEditor<number>(null);
  for (let row = 0; row < 64; row++) editor.set(row, 0, row);
  const cells = editor.finish().cells, cache = new WeakMap<object, boolean>();
  expect([...storedCells(cells)]).toHaveLength(64);
  let visits = 0;
  expect(() => [...storedCellsMatching(cells, () => false, cache, () => {
    if (++visits > 10) throw Error("predicate budget");
  })]).toThrow("predicate budget");
  expect(visits).toBe(11);
  visits = 0;
  expect([...storedCellsMatching(cells, () => false, cache, () => visits++)]).toEqual([]);
  expect(visits).toBe(67); // two directory leaves, the block, and 64 payloads.
  visits = 0;
  expect([...storedCellsMatching(cells, () => false, cache, () => visits++)]).toEqual([]);
  expect(visits).toBe(1);
});

it("retains public snapshots and exact history through cross-block structural edits and strict reload", async () => {
  const runtime = createWorkbookRuntime({rows: 200, cols: 3}, error => {throw error;});
  try {
    const sheetId = "sheet-1";
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 31, col: 0, input: "4"}, {row: 63, col: 0, input: "7"},
      {row: 64, col: 0, input: "=A64+1"}, {row: 127, col: 1, input: "retained"},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    expect(before.cell(sheetId, {row: 64, col: 0})?.value).toEqual({kind: "number", value: 8});
    const moved = await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 63, count: 2});
    expect(moved.status).toBe("committed");
    if (moved.status !== "committed") throw Error("Expected structural change");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().cell(sheetId, {row: 66, col: 0})?.value).toEqual({kind: "number", value: 8});
    expect(before.document()).toEqual(document);
    await runtime.restore(moved.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document);
    await runtime.restore(moved.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(after);} finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});

it("preserves document radix order for logical rows and columns and permits abandoning block collection", () => {
  const build = new CellEditor<number>(null);
  for (const row of [128, 16, 15, 64, 63, 32, 31, 0]) for (const col of [256, 16, 15, 0]) build.set(row, col, row);
  const base = build.finish().cells;
  const ordered = [...finish(planOrderedStoredCells(base))];
  expect(ordered).toHaveLength(32);
  expect(ordered.map(([row, col]) => [row, col])).toEqual(
    [0, 16, 32, 64, 128, 15, 31, 63].flatMap(row => [0, 256, 16, 15].map(col => [row, col])));
  const wide = new CellEditor<number>(null);
  for (let col = 0; col < 256; col++) wide.set(64, col, col);
  const cells = wide.finish().cells, plan = planOrderedStoredCells(cells);
  expect(plan.next().done).toBe(false);
  plan.return([]); expect(plan.next().done).toBe(true);
  expect([...storedCells(cells)]).toHaveLength(256);
});

it("matches the previous document iterator across radix carries and maximum safe coordinates", () => {
  const rows = [0, 1, 16, 32, 63, 64, 127, 128, 255, 256, 1024, 4096, 2 ** 32, 2 ** 48, Number.MAX_SAFE_INTEGER - 1, Number.MAX_SAFE_INTEGER];
  const columns = [0, 1, 16, 256, Number.MAX_SAFE_INTEGER];
  const builder = new CellStoreBuilder<string>();
  let reference: NumericTree<NumericTree<string>> = null;
  for (const row of rows) {
    let values: NumericTree<string> = null;
    for (const col of columns) {const value = `${row}:${col}`; builder.add(row, col, value); values = setNumeric(values, col, value);}
    reference = setNumeric(reference, row, values);
  }
  const expected = [...numericEntries(reference)].flatMap(([row, values]) =>
    [...numericEntries(values as NumericTree<string>)].map(([col, value]) => [row, col, value]));
  const actual = [...finish(planOrderedStoredCells(finish(builder.planFinish())))];
  expect(actual).toHaveLength(80); expect(expected).toHaveLength(80);
  expect(actual).toEqual(expected);
});
