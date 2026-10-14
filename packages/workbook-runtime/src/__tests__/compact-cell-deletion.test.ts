import {expect, it, vi} from "vitest";
import {PackedGraphCodec} from "../internal/packed-graph";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import type {CellBlockCodec} from "../internal/cell-store-codec";
import {ownData} from "../internal/owned-data";

function finish<T>(plan: Generator<void, T>): T {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}
function fixture() {
  let reads = 0;
  const codec: CellBlockCodec<number | undefined> = {equals: Object.is, pack: values => {
    const owned = ownData(values); return {read: index => {reads++; return owned[index];}};
  }};
  const builder = new CellStoreBuilder(codec);
  for (let row = 0; row < 64; row++) builder.add(row, 0, row === 31 ? undefined : row);
  return {cells: finish(builder.planFinish()), reads: () => reads, reset: () => {reads = 0;}};
}

it("deletes complete blocks without payload reads until plain public effects are requested", () => {
  const source = fixture(), editor = new CellEditor(source.cells);
  for (let row = 0; row < 64; row++) {editor.delete(row, 0); editor.delete(row, 0);}
  expect(source.reads()).toBe(0);
  const result = finish(editor.planFinishProjection()); expect(result.cells).toBeNull(); expect(result.changed).toBe(true);
  expect(source.reads()).toBe(0); expect(editor.read(31, 0)).toEqual({present: false});
  const effects = [...result.changes]; expect(effects).toHaveLength(64); expect(source.reads()).toBe(64);
  for (const change of effects) {
    expect(Object.keys(change)).toEqual(["row", "col", "before", "after"]);
    expect(change.before).toEqual({present: true, value: change.row === 31 ? undefined : change.row});
    expect(change.after).toEqual({present: false}); expect(Object.isFrozen(change)).toBe(true);
    expect(Object.isFrozen(change.before)).toBe(true); expect(Object.isFrozen(change.after)).toBe(true);
    expect(Object.getOwnPropertyDescriptor(change.before, "value")?.get).toBeUndefined();
    expect(ownData(change)).toEqual(change);
  }
  expect([...result.changes]).toEqual(effects); expect(source.reads()).toBe(64);
});

it("materializes only retained slots in partial blocks and preserves net cancellation", () => {
  const source = fixture(), editor = new CellEditor(source.cells);
  for (let row = 0; row < 32; row++) editor.delete(row, 0);
  const cells = finish(editor.planFinishCells()); expect(source.reads()).toBe(32);
  expect([...storedCells(cells)]).toHaveLength(32);
  expect(readStoredCell(cells, 31, 0)).toEqual({present: false});
  expect(readStoredCell(cells, 32, 0)).toEqual({present: true, value: 32});
  const restore = new CellEditor(source.cells); restore.delete(31, 0); restore.set(31, 0, undefined);
  const restored = restore.finish(); expect(restored.cells).toBe(source.cells); expect(restored.changes).toHaveLength(0);
  const absent = new CellEditor<number | undefined>(null); absent.set(31, 0, undefined); absent.delete(31, 0);
  const canceled = absent.finish(); expect(canceled.cells).toBeNull(); expect(canceled.changes).toHaveLength(0);
});

it("retains the ordinary owned before/after contract when finishing deferred deletions publicly", () => {
  const source = fixture(), editor = new CellEditor(source.cells);
  for (let row = 0; row < 64; row++) editor.delete(row, 0);
  const result = editor.finish(); expect(result.cells).toBeNull(); expect(result.changes).toHaveLength(64);
  expect(source.reads()).toBe(64); expect(Object.isFrozen(result.changes)).toBe(true);
  for (const change of result.changes) expect(ownData(change)).toBe(change);
  expect(readStoredCell(source.cells, 31, 0)).toEqual({present: true, value: undefined});
});

it("clears a literal-only workbook without expanding deleted graphs and restores exact history", async () => {
  const {createWorkbookRuntime} = await import("../index"), runtime = createWorkbookRuntime({rows: 256, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 256}, (_, row) => ({row, col: 0, input: String(row + 1)}))});
  const before = runtime.snapshot(), document = before.document(), reads = vi.spyOn(PackedGraphCodec.prototype, "read");
  let cleared: Awaited<ReturnType<typeof runtime.execute>>;
  try {
    cleared = await runtime.execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 255, col: 0}}]});
    expect(reads).not.toHaveBeenCalled();
  } finally {reads.mockRestore();}
  expect(runtime.snapshot().nonBlankCells("sheet-1", [{start: {row: 0, col: 0}, end: {row: 255, col: 0}}])).toEqual([]);
  if (cleared.status !== "committed") throw Error("Clear did not commit");
  await runtime.restore(cleared.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(document); expect(before.document()).toEqual(document);
  await runtime.restore(cleared.commit.history, "redo"); expect(runtime.snapshot().document().sheets["sheet-1"].cells).toEqual([]);
  runtime.dispose();
});

it("retains normal invalidation for partial clears and formulas on another sheet", async () => {
  const {createWorkbookRuntime} = await import("../index"), runtime = createWorkbookRuntime({rows: 256, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "3"}]});
  await runtime.execute({kind: "sheet.create", name: "Formula"});
  const other = runtime.snapshot().document().sheetOrder[1];
  await runtime.execute({kind: "cells.write", sheetId: other, writes: [{row: 0, col: 0, input: "=Sheet1!A1+Sheet1!A2"}]});
  expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 5});
  await runtime.execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
  expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  const cleared = await runtime.execute({kind: "cells.clearAll", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 255, col: 0}}]});
  expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 0});
  if (cleared.status !== "committed") throw Error("Clear did not commit");
  await runtime.restore(cleared.commit.history, "undo"); expect(runtime.snapshot().cell(other, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 2});
  runtime.dispose();
});

it("preserves metadata, empty skips, overlap accounting and cancellation in field-based clearing", async () => {
  const {planSparseClearCells} = await import("../features/clear-content"), {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const codec = new (await import("../internal/packed-cell-codec")).PackedCellCodec<import("../model/workbook").AuthoredCell>();
  const editor = new CellEditor<import("../model/workbook").AuthoredCell>(null, codec);
  for (let row = 0; row < 256; row++) editor.set(row, 0, {content: {kind: "literal", input: row === 0 ? "" : "1", value: row === 0 ? null : {kind: "number", value: 1}},
    ...(row === 1 ? {format: {bold: false}} : row === 2 ? {format: undefined} : {})});
  const cells = finish(editor.planFinishCells()), bounds = [{topLeft: {row: 0, col: 0}, bottomRight: {row: 255, col: 0}}];
  const result = finish(planSparseClearCells(cells, bounds, createCalculationBudget(resolveCalculationLimits())));
  expect(readStoredCell(result.cells, 0, 0).present).toBe(true);
  expect(readStoredCell(result.cells, 1, 0)).toEqual({present: true, value: {content: {kind: "literal", input: "", value: null}, format: {bold: false}}});
  const explicit = readStoredCell(result.cells, 2, 0); if (!explicit.present) throw Error("Missing metadata cell");
  expect(Object.hasOwn(explicit.value, "format")).toBe(true); expect(explicit.value.format).toBeUndefined();
  expect([...result.changes]).toHaveLength(255);
  const overlaps = finish(planSparseClearCells(cells, [...bounds, ...bounds], createCalculationBudget(resolveCalculationLimits())));
  expect([...overlaps.changes]).toHaveLength(255);
  expect(() => finish(planSparseClearCells(cells, [...bounds, ...bounds], createCalculationBudget(resolveCalculationLimits({maxCellReads: 300}))))).toThrow("maxCellReads");
  const canceled = planSparseClearCells(cells, bounds, createCalculationBudget(resolveCalculationLimits()));
  expect(canceled.next().done).toBe(false); canceled.return({cells: null, changes: [], changed: false});
  expect(readStoredCell(cells, 255, 0).present).toBe(true);
});
