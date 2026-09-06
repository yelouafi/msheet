import type { PivotDefinition } from "@msheet/core/pivot-definition";
import type { Immutable } from "../internal/owned-data";
import type { StoredDomain } from "../model/value";
import type { CalculationBudget } from "../model/calculation-limits";

/** Check authored uses, including manual Pivots whose historical captures have
 * not refreshed. Display/member labels are not source-field identities. */
export function validatePivotFieldRemoval(removedIds: ReadonlySet<string>,
  definition: Immutable<StoredDomain<PivotDefinition>>, budget: CalculationBudget): void {
  const check = (id: string) => {
    budget.charge("maxDependencyEdges", 1);
    if (removedIds.has(id)) throw new TypeError("A PivotTable still uses a removed table column.");
  };
  for (const id of [...definition.rowFieldIds, ...definition.columnFieldIds, ...(definition.showItemsWithNoDataFieldIds ?? [])]) check(id);
  for (const item of [...definition.filters, ...(definition.subtotals ?? []), ...(definition.dateGroupings ?? []),
    ...(definition.numericGroupings ?? []), ...(definition.manualGroupings ?? []), ...(definition.sort ?? [])]) check(item.fieldId);
  for (const measure of definition.measures) {
    check(measure.sourceFieldId);
    if (measure.valueCalculation && "baseFieldId" in measure.valueCalculation) check(measure.valueCalculation.baseFieldId);
  }
}
