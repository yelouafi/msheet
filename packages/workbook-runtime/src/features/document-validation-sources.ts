import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type { DataValidationRule } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Named list sources resolve at use time and may become unresolved when a name
 * is removed. Explicit range sources require an owner unless marked deleted. */
export function validateDocumentValidationSources(
  rules: readonly Immutable<DataValidationRule>[],
  sheets: Readonly<Record<string, {readonly gridRows: number; readonly gridCols: number}>>,
  budget: CalculationBudget,
) {
  for (const rule of rules) {
    budget.charge("maxCellReads", 1);
    if (rule.condition.kind !== "list" || rule.condition.source.kind !== "range") continue;
    const source = rule.condition.source;
    if (source.broken) continue;
    if (!Object.hasOwn(sheets, source.sheetId)) throw new TypeError("Missing validation list source worksheet.");
    for (const point of [source.range.start, source.range.end]) {
      if (!Number.isSafeInteger(point.row) || !Number.isSafeInteger(point.col)
        || point.row < 0 || point.col < 0 || point.row >= MAX_ROWS || point.col >= MAX_COLS) throw new TypeError("Validation list source is outside its worksheet.");
    }
  }
}
