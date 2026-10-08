import type { AuthoredPivot } from "../model/workbook";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

type Definition = Immutable<AuthoredPivot["definition"]>;
/** User Pivot edits own ordinary filters. Slicer filters remain owned by their
 * slicer commands; complete read-back definitions may repeat them unchanged. */
export function preparePivotFilterOwnership(definition: Definition, previous: Definition["filters"], budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", definition.filters.length + previous.length);
  const owned = new Map(previous.filter(filter => filter.kind === "slicerItems").map(filter => [filter.id, filter]));
  for (const filter of definition.filters) {
    budget.charge("maxCellReads", 1);
    if (filter.kind === "slicerItems" ? !equalData(filter, owned.get(filter.id)) : filter.id.startsWith("pivot-slicer-filter:"))
      return {status: "rejected" as const, code: "slicerFilterOwned", message: "Change slicer filters through slicer commands."};
  }
  const filters: Definition["filters"][number][] = definition.filters.filter(filter => filter.kind !== "slicerItems");
  for (let index = 0; index < previous.length; index++) {
    budget.charge("maxCellReads", 1);
    const filter = previous[index];
    if (filter.kind === "slicerItems") filters.splice(Math.min(index, filters.length), 0, filter);
  }
  return {status: "prepared" as const, definition: equalData(filters, definition.filters) ? definition : ownData({...definition, filters})};
}
