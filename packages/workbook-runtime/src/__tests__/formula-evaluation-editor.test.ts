import {expect, it} from "vitest";
import {FormulaEvaluationEditor} from "../features/formula-evaluation-editor";
import {CellEditor, storedCells, type CellStore} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
import type {FormulaEvaluationInput} from "../model/workbook";

const before = ownData({timeZoneOffsetMinutes: 0, time: 1, randomSeed: 2}), after = ownData({timeZoneOffsetMinutes: 0, time: 3, randomSeed: 4});
function finish(editor: FormulaEvaluationEditor) {
  const plan = editor.planFinishCells(); let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

it("matches ordinary stamp edits across mixed rows, safe-integer coordinates, removals and overwrites", () => {
  const initial = new CellEditor<FormulaEvaluationInput>(null);
  for (const row of [0, 1, 17, 524288]) for (const col of [0, 2, 8192]) initial.set(row, col, before);
  let base = initial.finish().cells;
  const batches = [
    [[0, 0, true], [0, 2, false], [1, 2, true], [17, 0, false], [524288, 8192, true], [100, 1, true]],
    [[100, 1, false], [0, 0, false], [0, 0, true], [1, 2, false], [1, 2, true], [524288, 0, true]],
  ] as const;
  for (const batch of batches) {
    const reference = new CellEditor(base), editor = new FormulaEvaluationEditor(base, after);
    for (const [row, col, present] of batch) {
      if (present) {reference.set(row, col, after); editor.set(row, col, after);}
      else {reference.delete(row, col); editor.delete(row, col);}
    }
    const result = finish(editor);
    expect([...storedCells(result)]).toEqual([...storedCells(reference.finish().cells)]);
    base = result;
  }
  expect(finish(new FormulaEvaluationEditor(base, after))).toBe(base);
  const unchanged = new FormulaEvaluationEditor(base, after);
  unchanged.set(0, 0, after); unchanged.delete(999, 999);
  expect(finish(unchanged)).toBe(base);
});

it("seals a resumable stamp update without changing the old tree or repeating writes", () => {
  const initial = new CellEditor<FormulaEvaluationInput>(null);
  for (let row = 0; row < 1000; row++) initial.set(row, 0, before);
  const base = initial.finish().cells, editor = new FormulaEvaluationEditor(base, after);
  for (let row = 500; row < 1000; row++) editor.set(row, 0, after);
  const plan = editor.planFinishCells();
  expect(() => editor.set(1, 0, after)).toThrow("closed");
  let pauses = 0, step = plan.next();
  while (!step.done) {pauses++; step = plan.next();}
  expect(pauses).toBeGreaterThan(0);
  for (const [row, , input] of storedCells(step.value)) expect(input).toBe(row < 500 ? before : after);
  for (const [, , input] of storedCells(base)) expect(input).toBe(before);
  const abandoned = new FormulaEvaluationEditor(base, after);
  for (let row = 0; row < 1000; row++) abandoned.set(row, 0, after);
  const discarded = abandoned.planFinishCells();
  expect(discarded.next().done).toBe(false);
  discarded.return(null as CellStore<FormulaEvaluationInput>);
  expect(discarded.next().done).toBe(true);
  for (const [, , input] of storedCells(base)) expect(input).toBe(before);
});
