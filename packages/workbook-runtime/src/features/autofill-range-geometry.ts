import {getAutofillPlan} from "@msheet/core/autofill-plan";
import {normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {prepareFillRangeGeometry, type FillRangeGeometry} from "./fill-range-geometry";

export function prepareAutofillRangeGeometry(range: Immutable<CellRange>, target: Readonly<CellCoord>,
  grid: {rows: number; cols: number}, budget: CalculationBudget): Immutable<FillRangeGeometry> {
  // Reuse strict worksheet-local source validation before deriving any geometry.
  prepareFillRangeGeometry(range, "down", grid, budget);
  if (!target || ![target.row, target.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || target.row >= grid.rows || target.col >= grid.cols) throw new TypeError("Autofill target is outside its worksheet.");
  const source = normalizeBounds(range);
  const plan = getAutofillPlan({activeCell: {...range.start}, ranges: [{start: {...range.start}, end: {...range.end}}]}, target);
  const direction = plan?.direction ?? "down", axis = direction === "up" || direction === "down" ? "row" : "col";
  return ownData({repeating: true, source, bounds: plan?.expanded ?? source, target: plan?.extension ?? null,
    direction, axis, sourceIndex: source.topLeft[axis]});
}
