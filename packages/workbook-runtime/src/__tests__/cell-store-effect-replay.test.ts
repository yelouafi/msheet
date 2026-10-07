import {expect, it} from "vitest";
import {CellEditor} from "../internal/cell-store";

function finish<T>(plan: Generator<void, T, unknown>) {let step = plan.next(); while (!step.done) step = plan.next(); return step.value;}

it("replays only net captured effects after finalization without exposing mutable payloads", () => {
  const initial = new CellEditor<{value: string}>(null);
  initial.set(0, 0, {value: "original"});
  const base = initial.finish().cells, editor = new CellEditor(base);
  const supplied = {value: "new"};
  editor.set(1, 0, supplied); supplied.value = "mutated";
  editor.delete(0, 0);
  editor.set(2, 0, {value: "temporary"}); editor.delete(2, 0);
  const plan = editor.planFinishProjection();
  expect(() => editor.set(3, 0, supplied)).toThrow("closed");
  const result = finish(plan), first = [...result.changes];
  expect(result.changed).toBe(true);
  expect(first).toHaveLength(2);
  expect(first.find(change => change.row === 1)?.after).toEqual({present: true, value: {value: "new"}});
  expect(first.find(change => change.row === 0)?.before).toEqual({present: true, value: {value: "original"}});
  for (const change of first) {
    expect(Object.isFrozen(change)).toBe(true);
    expect(Object.isFrozen(change.before)).toBe(true);
    expect(Object.isFrozen(change.after)).toBe(true);
    if (change.after.present) expect(Object.isFrozen(change.after.value)).toBe(true);
  }
  expect([...result.changes]).toEqual(first);
});
