import {ownData} from "@msheet/core/owned-data";
import type {CalculationBudget} from "@msheet/workbook-runtime";

type Region = {
  readonly filter?: {hiddenRows?: Readonly<Record<number, true>>};
  readonly complete: boolean;
  readonly top: number;
  readonly bottom: number;
};

/** Attribute the file's single hidden bit to every represented owner, retaining
 * manual fallback wherever an unrepresented owner covers the same row. */
export function* planAttributeFilterRows(rows: Iterable<{readonly index: number; readonly hidden?: boolean}>,
  regions: readonly Region[], manual: Record<number, boolean>, budget: CalculationBudget) {
  const snapshots = regions.map(() => ({} as Record<number, true>));
  let work = 0;
  for (const {index: row, hidden} of rows) {
    budget.charge("maxCellReads", 1);
    if (++work % 1024 === 0) yield;
    if (!hidden) continue;
    let represented = false, fallback = false;
    for (const [index, region] of regions.entries()) {
      budget.charge("maxExpressionSteps", 1);
      if (row < region.top || row > region.bottom) continue;
      if (region.complete && region.filter) {
        represented = true;
        budget.charge("maxMaterializedCells", 1);
        snapshots[index][row] = true;
      } else fallback = true;
    }
    if (!represented || fallback) {budget.charge("maxMaterializedCells", 1); manual[row] = true;}
    else delete manual[row];
  }
  for (const [index, region] of regions.entries()) if (region.complete && region.filter)
    region.filter.hiddenRows = ownData(snapshots[index]);
}
