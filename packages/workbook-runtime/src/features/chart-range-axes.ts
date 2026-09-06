import type { ChartRangeReference } from "../model/chart";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "../model/calculation-limits";

/** Derive axes only when their Cartesian product is exactly the reference's
 * membership, unless allowMissing requests a sparse layout whose absent cells
 * must be supplied as null. Inputs are decoded chart references. */
export function selectChartRangeAxes(reference: Immutable<ChartRangeReference>, limits: CalculationLimits, budget: CalculationBudget, allowMissing = false) {
  const areas = unionRuleRanges(reference.areas ?? [reference.range!], budget);
  const intervals = (axis: "row" | "col") => {
    budget.charge("maxMaterializedCells", areas.length);
    const sorted = areas.map(area => ({start: area.start[axis], end: area.end[axis]}))
      .sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a.start - b.start || a.end - b.end;});
    const merged: {start: number; end: number}[] = [];
    for (const item of sorted) {
      budget.charge("maxCellReads", 1);
      const previous = merged[merged.length - 1];
      if (previous && item.start <= previous.end + 1) previous.end = Math.max(previous.end, item.end);
      else merged.push({...item});
    }
    return merged;
  };
  const rows = intervals("row"), columns = intervals("col");
  const length = (axis: typeof rows) => axis.reduce((sum, item) => sum + BigInt(item.end) - BigInt(item.start) + 1n, 0n);
  const rowCount = length(rows), colCount = length(columns);
  let membership = 0n;
  for (const area of areas) {
    budget.charge("maxCellReads", 1);
    membership += (BigInt(area.end.row) - BigInt(area.start.row) + 1n) * (BigInt(area.end.col) - BigInt(area.start.col) + 1n);
  }
  if (!allowMissing && membership !== rowCount * colCount) return null;
  if (rowCount * colCount > BigInt(limits.maxArrayCells)) throw new CalculationLimitError("maxArrayCells");
  budget.charge("maxMaterializedCells", Number(rowCount + colCount));
  const expand = (axis: typeof rows) => {
    const result: number[] = [];
    for (const item of axis) for (let value = item.start; value <= item.end; value++) {
      budget.charge("maxExpressionSteps", 1);
      result.push(value);
    }
    return result;
  };
  return ownData({sheetId: reference.sheetId, rows: expand(rows), columns: expand(columns)});
}
