import type { WorksheetProtection, WorksheetEditableRange } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Project durable coverage only. Authorizing the structural command and
 * verifying passwords remain separate; this helper never grants access. */
export function prepareStructuralProtection(current: Immutable<WorksheetProtection> | undefined,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (!current?.editableRanges) return current;
  const editableRanges: Immutable<WorksheetEditableRange>[] = [];
  for (const entry of current.editableRanges) {
    budget.charge("maxCellReads", 1);
    const ranges = [];
    for (const range of entry.ranges) {
      budget.charge("maxCellReads", 1);
      const projected = projectStructuralRange(range, axis, splice);
      if (projected) {budget.charge("maxMaterializedCells", 1); ranges.push(projected);}
    }
    if (!ranges.length) continue;
    budget.charge("maxMaterializedCells", 1);
    editableRanges.push(equalData(ranges, entry.ranges) ? entry : ownData({...entry, ranges}));
  }
  return equalData(editableRanges, current.editableRanges) ? current : ownData({...current, editableRanges});
}
