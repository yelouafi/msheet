import {expect, it} from "vitest";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";

it("produces the same owned store for net writes without exporting effects", () => {
  const seed = new CellEditor<{text: string}>(null);
  for (let row = 0; row < 400; row++) seed.set(row, 0, {text: String(row)});
  const base = seed.finish().cells, before = [...storedCells(base)];
  const projection = new CellEditor(base), reference = new CellEditor(base);
  const input = {text: "captured"};
  for (const editor of [projection, reference]) {
    for (let row = 0; row < 400; row++) {
      if (row % 2 === 0) editor.delete(row, 0);
      else editor.set(row, 0, input);
    }
    editor.set(500, 0, input); editor.delete(500, 0);
    editor.set(501, 0, input); editor.set(501, 0, {text: "last"});
  }
  input.text = "changed externally";
  const plan = projection.planFinishCells();
  expect(() => projection.set(0, 0, input)).toThrow("closed");
  expect(() => projection.planFinish()).toThrow("closed");
  expect(() => projection.planFinishCells()).toThrow("closed");
  let step = plan.next(), yields = 0;
  while (!step.done) {yields++; expect(step.value).toBeUndefined(); step = plan.next();}
  expect(yields).toBeGreaterThan(1);
  expect([...storedCells(step.value)]).toEqual([...storedCells(reference.finish().cells)]);
  expect([...storedCells(base)]).toEqual(before);
  const captured = readStoredCell(step.value, 1, 0);
  expect(captured).toEqual({present: true, value: {text: "captured"}});
  expect(Object.isFrozen(step.value)).toBe(true);
  expect(captured.present && Object.isFrozen(captured.value)).toBe(true);
});

it("cancels projection finalization without publishing or reopening its editor", () => {
  const seed = new CellEditor<number>(null); seed.set(0, 0, 7);
  const base = seed.finish().cells, editor = new CellEditor(base);
  for (let row = 1; row < 400; row++) editor.set(row, 0, row);
  const plan = editor.planFinishCells(); expect(plan.next().done).toBe(false);
  plan.return(undefined as never);
  expect(plan.next().done).toBe(true);
  expect(() => editor.delete(0, 0)).toThrow("closed");
  expect([...storedCells(base)]).toEqual([[0, 0, 7]]);
  const unchanged = new CellEditor(base).planFinishCells().next();
  expect(unchanged.done).toBe(true); expect(unchanged.value).toBe(base);
});
