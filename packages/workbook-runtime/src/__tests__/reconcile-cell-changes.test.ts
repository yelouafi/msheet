import { expect, it } from "vitest";
import { CellEditor } from "../internal/cell-store";
import { reconcileCellChanges } from "../internal/reconcile-cell-changes";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("removes intermediate edits that return to the original value and restores storage identity", () => {
  const initial = new CellEditor<string>(null); initial.set(0, 0, "old"); const base = initial.finish().cells;
  const first = new CellEditor<string>(base); first.set(0, 0, "temporary"); const one = first.finish();
  const second = new CellEditor<string>(one.cells); second.set(0, 0, "old"); const two = second.finish();
  const result = reconcileCellChanges(base, two.cells, [one.changes, two.changes], budget());
  expect(result.cells).toBe(base); expect(result.changes).toEqual([]);
});

it("retains an empty final store and a single original-to-deleted effect", () => {
  const initial = new CellEditor<string>(null); initial.set(0, 0, "old"); const base = initial.finish().cells;
  const first = new CellEditor<string>(base); first.set(0, 0, "temporary"); const one = first.finish();
  const second = new CellEditor<string>(one.cells); second.delete(0, 0); const two = second.finish();
  const result = reconcileCellChanges(base, two.cells, [one.changes, two.changes], budget());
  expect(result.cells).toBeNull();
  expect(result.changes).toEqual([{row: 0, col: 0, before: {present: true, value: "old"}, after: {present: false}}]);
});
