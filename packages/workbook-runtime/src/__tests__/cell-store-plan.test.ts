import {expect, it} from "vitest";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";

it("revokes writes when finalization is requested and resumes captured net edits", () => {
  const original = new CellEditor<{text: string}>(null);
  for (let row = 0; row < 400; row++) original.set(row, 0, {text: String(row)});
  const before = original.finish().cells;
  const retained = [...storedCells(before)];
  const editor = new CellEditor(before);
  const callerValue = {text: "replacement"};
  for (let row = 0; row < 400; row++) {
    if (row % 2 === 0) editor.delete(row, 0);
    else editor.set(row, 0, callerValue);
  }
  callerValue.text = "caller mutation";
  const plan = editor.planFinish();
  expect(() => editor.set(500, 0, {text: "late"})).toThrow("closed");
  expect(() => editor.delete(0, 0)).toThrow("closed");
  expect(() => editor.finish()).toThrow("closed");
  expect(() => editor.planFinish()).toThrow("closed");
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    pauses++;
    expect(step.value).toBeUndefined();
    expect([...storedCells(before)]).toEqual(retained);
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(1);
  expect(step.value.changes).toHaveLength(400);
  expect([...storedCells(step.value.cells)]).toHaveLength(200);
  for (let row = 0; row < 400; row++) {
    expect(readStoredCell(step.value.cells, row, 0)).toEqual(row % 2 === 0
      ? {present: false} : {present: true, value: {text: "replacement"}});
    const change = step.value.changes[row]!;
    expect(change).toEqual({row, col: 0, before: {present: true, value: {text: String(row)}},
      after: row % 2 === 0 ? {present: false} : {present: true, value: {text: "replacement"}}});
    expect(Object.isFrozen(change)).toBe(true);
    expect(Object.isFrozen(change.before)).toBe(true);
    expect(Object.isFrozen(change.after)).toBe(true);
    expect(Reflect.set(change.after, "present", false)).toBe(false);
  }
  expect(Object.isFrozen(step.value)).toBe(true);
  expect(Object.isFrozen(step.value.changes)).toBe(true);
  expect([...storedCells(before)]).toEqual(retained);
});

it("abandoning a finalization plan leaves its editor closed and its source unchanged", () => {
  const original = new CellEditor<number>(null);
  original.set(0, 0, 42);
  const before = original.finish().cells;
  const editor = new CellEditor(before);
  for (let row = 1; row <= 400; row++) editor.set(row, 0, row);
  const plan = editor.planFinish();
  expect(plan.next().done).toBe(false);
  plan.return(undefined as never);
  expect(plan.next().done).toBe(true);
  expect(() => editor.set(0, 0, 3)).toThrow("closed");
  expect([...storedCells(before)]).toEqual([[0, 0, 42]]);
});
