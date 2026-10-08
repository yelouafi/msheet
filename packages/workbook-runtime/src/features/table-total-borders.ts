import { normalizeBounds } from "@msheet/core/bounds";
import { createBorderEdgeKey } from "@msheet/core/borders";
import { TABLE_TOTAL_ROW_SEPARATOR } from "@msheet/core/table-cell-style";
import type { BorderEdge, SpreadsheetTable } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareCellBorders, type CellBorderWrite } from "./cell-borders";

/** Turn the implicit totals separator into ordinary top-edge contributions.
 * Preserve policy respects either adjacent cell's authored border. Replace
 * policy promotes the total cell's contribution through the normal allocator;
 * it never erases the neighboring owner's contribution. */
export function prepareTableTotalBorders(table: Immutable<SpreadsheetTable>, current: Readonly<Record<string, Immutable<BorderEdge>>>,
  nextOrder: number, existingBorderPolicy: "preserve" | "replace", budget: CalculationBudget) {
  if (existingBorderPolicy !== "preserve" && existingBorderPolicy !== "replace") throw new TypeError("Expected an explicit existing-border policy.");
  const bounds = normalizeBounds(table.range);
  if (![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid totals border geometry.");
  function* writes(): Generator<CellBorderWrite> {
    // Match the table's separator semantics: a one-row total-only footprint
    // has no preceding row separator, and hidden totals contribute nothing.
    if (!table.showTotals || bounds.bottomRight.row <= bounds.topLeft.row) return;
    budget.charge("maxCellReads", bounds.bottomRight.col - bounds.topLeft.col + 1);
    const row = bounds.bottomRight.row;
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col++) {
      const edge = current[createBorderEdgeKey("horizontal", row, col)];
      if (existingBorderPolicy === "preserve" && (edge?.start || edge?.end)) continue;
      yield {row, col, side: "top", style: {color: TABLE_TOTAL_ROW_SEPARATOR, width: 1, lineStyle: "double"}};
    }
  }
  return prepareCellBorders(current, writes(), nextOrder, budget);
}
