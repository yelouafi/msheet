import { resolvePivotRangeSourceGeometry } from "@msheet/pivot";
import type { PivotSource } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readCandidateDomainCell } from "./candidate-cell";

/** Capture field names before their physical header is removed. No surviving
 * data row is promoted into a schema definition. */
export function capturePivotRangeSchema(source: Immutable<Extract<PivotSource, {kind: "range"}>>,
  input: Parameters<typeof readCandidateDomainCell>[0] & {readonly grid: {readonly rows: number; readonly cols: number}},
  budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", source.fieldIds.length);
  const geometry = resolvePivotRangeSourceGeometry(source, {grid: input.grid,
    getCellData: (id, row, col) => {
      if (id !== source.sheetId) throw new TypeError("Unexpected Pivot schema worksheet.");
      return readCandidateDomainCell(input, row, col, budget);
    }});
  return ownData({...geometry, id: source.id, kind: "region" as const,
    revision: source.revision, refreshPolicy: source.refreshPolicy});
}
