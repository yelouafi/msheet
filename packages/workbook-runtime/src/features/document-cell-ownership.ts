import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import type { CellRange } from "@msheet/core/types";
import { readStoredCell, storedCells, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";

/** Cross-check already decoded cell stores. The root supplies this worksheet's
 * merge/table/generated rectangles; features receive no aggregate lookup power.
 * Numeric formula-result correctness and dependency rebuilding are separate. */
export function validateDocumentCellOwnership(input: {
  readonly authored: CellStore<AuthoredCell>;
  readonly calculated: CellStore<CalculatedCell>;
  readonly blockedSpillRanges: readonly Immutable<CellRange>[];
}, budget: CalculationBudget): void {
  for (const [row, col, cell] of storedCells<CalculatedCell>(input.calculated)) {
    budget.charge("maxCellReads", 2);
    const authored = readStoredCell<AuthoredCell>(input.authored, row, col);
    if (cell.spill?.kind === "child") {
      if (authored.present && (authored.value.content.kind === "formula"
        || authored.value.content.input.trim() !== "" || authored.value.content.value !== null)) {
        throw new TypeError("Document spill child conflicts with authored content.");
      }
      continue;
    }
    if (!authored.present) throw new TypeError("Document result has no authored owner.");
    const content = authored.value.content;
    if (cell.spill?.kind === "anchor") {
      if (content.kind !== "formula") throw new TypeError("Document spill anchor requires an authored formula.");
      const bounds = {topLeft: {row, col}, bottomRight: {row: row + cell.spill.height - 1, col: col + cell.spill.width - 1}};
      for (const range of input.blockedSpillRanges) {
        budget.charge("maxDependencyEdges", 1);
        if (doBoundsIntersect(bounds, normalizeBounds(range))) throw new TypeError("Document spill overlaps a merge, table or generated region.");
      }
    } else if (content.kind === "literal" && !equalData(cell.value, content.value)) {
      throw new TypeError("Document cached literal disagrees with authored content.");
    }
  }
  for (const [row, col, cell] of storedCells<AuthoredCell>(input.authored)) {
    budget.charge("maxCellReads", 1);
    if (cell.content.kind !== "formula") continue;
    budget.charge("maxCellReads", 1);
    const result = readStoredCell<CalculatedCell>(input.calculated, row, col);
    if (!result.present || result.value.spill?.kind === "child") throw new TypeError("Document formula has no matching cached result.");
  }
}
