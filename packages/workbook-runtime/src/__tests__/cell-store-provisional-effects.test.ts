import {expect, it} from "vitest";
import {CellEditor, readStoredCell} from "../internal/cell-store";

it("retains immutable reads across replaced drafts and publishes only final owned effects", () => {
  const initial = new CellEditor<{values: number[]}>(null);
  initial.set(0, 0, {values: [1]}); const base = initial.finish().cells;
  const editor = new CellEditor(base), input = {values: [2]};
  editor.set(0, 0, input); input.values.push(99);
  const held = editor.read(0, 0);
  expect(editor.read(0, 0)).toBe(held);
  expect(Reflect.set(held, "present", false)).toBe(false);
  if (!held.present) throw Error("Expected pending value");
  expect(() => (held.value.values as number[]).push(88)).toThrow();
  editor.delete(0, 0); expect(editor.read(0, 0)).toEqual({present: false});
  editor.set(0, 0, {values: [3]});
  const current = editor.read(0, 0);
  const invalid = Object.defineProperty({}, "values", {get() {throw Error("Must not invoke caller getter");}});
  expect(() => editor.set(0, 0, invalid as {values: number[]})).toThrow("accessors");
  expect(editor.read(0, 0)).toBe(current);
  const result = editor.finish();
  expect(result.changes).toEqual([{row: 0, col: 0, before: {present: true, value: {values: [1]}}, after: {present: true, value: {values: [3]}}}]);
  expect(held.value.values).toEqual([2]);
  expect(Reflect.set(result.changes[0]!.after, "present", false)).toBe(false);
  expect(readStoredCell(base, 0, 0)).toEqual({present: true, value: {values: [1]}});
});

it("allows retained reads during paused finalization without reopening writes or altering captured results", () => {
  const editor = new CellEditor<{value: number}>(null);
  for (let row = 0; row < 300; row++) {editor.set(row, 0, {value: -1}); editor.set(row, 0, {value: row});}
  const plan = editor.planFinish(); let step = plan.next();
  expect(step.done).toBe(false);
  const read = editor.read(250, 0);
  expect(editor.read(250, 0)).toBe(read);
  expect(Reflect.set(read, "present", false)).toBe(false);
  expect(() => editor.delete(250, 0)).toThrow("closed");
  while (!step.done) step = plan.next();
  expect(step.value.changes).toHaveLength(300);
  expect(step.value.changes[250]!.after).toEqual({present: true, value: {value: 250}});
  expect(Object.isFrozen(step.value.changes[250])).toBe(true);
  expect(editor.read(250, 0)).toBe(read);
});
