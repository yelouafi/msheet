import {expect, it} from "vitest";
import {loadWorkbookRuntime} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {CellStoreBuilder} from "../internal/cell-store-builder";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {CellPayloadDraft} from "../internal/cell-store-codec";
import {cellDirectory} from "../internal/cell-store-root";
import {draftCellBlock, sealCellBlock, writeBlockOffset} from "../internal/cell-store-block";
import {findNumeric} from "../internal/numeric-tree";

function finish<T>(plan: Generator<void, T>) {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

class CountingCodec<Value> extends PackedCellCodec<Value> {
  reused = 0;
  packed = 0;
  override pack(values: Parameters<PackedCellCodec<Value>["pack"]>[0]) {
    this.packed++;
    return super.pack(values);
  }
  override createDraft(): CellPayloadDraft<Value> {
    const draft = super.createDraft();
    return {...draft, writeCaptured: (offset, capture) => {
      this.reused++;
      draft.writeCaptured!(offset, capture);
    }};
  }
}

it("reuses encoded unchanged slots in base rank order while keeping held identities and old roots", () => {
  type RecordValue = {left: {n: number}; right: {n: number}; value: number};
  const codec = new CountingCodec<RecordValue>(), builder = new CellStoreBuilder<RecordValue>(codec);
  for (let row = 0; row < 64; row++) if (row !== 4) {
    const child = {n: row};
    builder.add(row, 0, {left: child, right: child, value: row});
  }
  const base = finish(builder.planFinish()), held = readStoredCell(base, 17, 0);
  if (!held.present) throw Error("Missing held sibling");
  expect(held.value.left).toBe(held.value.right);
  const baseBand = findNumeric(cellDirectory(base), 0)?.value;
  const block = findNumeric(baseBand ?? null, 0)?.value;
  if (!block) throw Error("Missing packed block");
  const equivalent = draftCellBlock(block, codec);
  writeBlockOffset(equivalent, 17, held.value);
  expect(sealCellBlock(equivalent, block, codec, true)).toBe(block);
  const editor = new CellEditor(base, codec, true);
  editor.set(0, 0, {left: {n: 100}, right: {n: 100}, value: 100});
  editor.delete(2, 0);
  editor.set(4, 0, {left: {n: 4}, right: {n: 4}, value: 4});
  editor.set(40, 0, {left: {n: 400}, right: {n: 400}, value: 400});
  const next = finish(editor.planFinishCells());
  expect(codec.reused).toBe(60);
  expect(codec.packed).toBe(0);
  expect([...storedCells(next)]).toHaveLength(63);
  for (let row = 0; row < 64; row++) {
    const cell = readStoredCell(next, row, 0);
    if (row === 2) expect(cell.present).toBe(false);
    else {
      expect(cell.present).toBe(true);
      if (cell.present) expect(cell.value.value).toBe(row === 0 ? 100 : row === 40 ? 400 : row);
    }
  }
  const sibling = readStoredCell(next, 17, 0);
  if (!sibling.present) throw Error("Missing retained sibling");
  expect(sibling.value).toBe(held.value);
  expect(sibling.value.left).toBe(held.value.left);
  expect(sibling.value.left).toBe(sibling.value.right);
  expect(readStoredCell(base, 2, 0).present).toBe(true);
  expect(readStoredCell(base, 4, 0).present).toBe(false);
  const unchanged = new CellEditor(next, codec, true);
  unchanged.set(17, 0, {left: {n: 17}, right: {n: 17}, value: 17});
  // The replacement above has distinct children, so it is a real alias change.
  expect(finish(unchanged.planFinishCells())).not.toBe(next);
  const noOp = new CellEditor(next, codec, true);
  noOp.set(40, 0, {left: {n: 400}, right: {n: 400}, value: 400});
  expect(finish(noOp.planFinishCells())).toBe(next);
  const cancelled = new CellEditor(next, codec, true);
  cancelled.set(1, 0, {left: {n: -1}, right: {n: -1}, value: -1});
  const plan = cancelled.planFinishCells();
  plan.return(null);
  expect(plan.next().done).toBe(true);
  expect(readStoredCell(next, 1, 0)).toEqual({present: true,
    value: {left: {n: 1}, right: {n: 1}, value: 1}});
});

it("keeps the generic fallback when a touched block drops below packed occupancy", () => {
  const codec = new CountingCodec<{value: number}>(), builder = new CellStoreBuilder<{value: number}>(codec);
  for (let row = 0; row < 8; row++) builder.add(row, 0, {value: row});
  const base = finish(builder.planFinish()), editor = new CellEditor(base, codec, true);
  editor.delete(0, 0);
  const next = finish(editor.planFinishCells());
  expect(codec.reused).toBe(0);
  expect(codec.packed).toBe(1);
  expect([...storedCells(next)]).toHaveLength(7);
  expect(readStoredCell(base, 0, 0).present).toBe(true);
  const referenceEditor = new CellEditor(next, codec, true);
  referenceEditor.set(1, 0, {value: 100});
  const edited = finish(referenceEditor.planFinishCells());
  expect(codec.reused).toBe(0);
  expect([...storedCells(edited)]).toHaveLength(7);
  expect(readStoredCell(next, 1, 0)).toEqual({present: true, value: {value: 1}});
});

it("keeps calculated results, retained snapshots, undo and reload exact after scalar edits", async () => {
  const runtime = new WorkbookRuntime({rows: 72, cols: 2}, error => {throw error;});
  const sheetId = "sheet-1";
  try {
    const writes = Array.from({length: 70}, (_, row) => [
      {row, col: 0, input: String(row)}, {row, col: 1, input: `=A${row + 1}+1`},
    ]).flat();
    expect((await runtime.execute({kind: "cells.write", sheetId, writes})).status).toBe("committed");
    const before = runtime.snapshot(), previous = runtime.read().state.calculation.cells[sheetId];
    const held = readStoredCell(previous, 17, 1);
    if (!held.present) throw Error("Missing calculated sibling");
    const edited = await runtime.execute({kind: "cells.write", sheetId,
      writes: [{row: 0, col: 0, input: "200"}, {row: 64, col: 0, input: "300"}]});
    expect(edited.status).toBe("committed");
    if (edited.status !== "committed") throw Error("Edit rejected");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 201});
    expect(runtime.snapshot().cell(sheetId, {row: 64, col: 1})?.value).toEqual({kind: "number", value: 301});
    expect(before.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
    const sibling = readStoredCell(runtime.read().state.calculation.cells[sheetId], 17, 1);
    if (!sibling.present) throw Error("Missing retained calculated sibling");
    expect(sibling.value).toBe(held.value);
    const after = runtime.read().state;
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed");
    expect(runtime.read().state.calculation.cells[sheetId]).toBe(previous);
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed");
    expect(runtime.read().state).toBe(after);
    const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      try {expect(loaded.runtime.snapshot().document()).toEqual(document);}
      finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
});
