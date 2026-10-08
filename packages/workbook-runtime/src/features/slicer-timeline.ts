import type { PivotSourceFieldKind } from "@msheet/pivot";
import type { CalculationBudget } from "../model/calculation-limits";

export function validateTimelineField(fields: readonly {readonly id: string; readonly kind?: PivotSourceFieldKind}[],
  fieldId: string, budget: CalculationBudget): void {
  budget.charge("maxCellReads", fields.length);
  const field = fields.find(field => field.id === fieldId);
  if (field?.kind !== "date" && field?.kind !== "date-time") throw new TypeError("Timeline requires a date or date-time source field.");
}
