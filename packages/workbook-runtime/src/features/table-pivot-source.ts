import type { SpreadsheetTable } from "@msheet/core/types";
import { createPivotRegionSource, resolvePivotTableSourceGeometry } from "@msheet/pivot";
import { detachData } from "../internal/detach-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotSource } from "../model/workbook";

/** Remove table ownership while retaining the current schema and exact body.
 * No source values are read and no cached Pivot result is refreshed here. The
 * command coordinator assigns revisions and applies refresh policy at commit. */
export function prepareTablePivotSource(source: Immutable<PivotSource>, table: Immutable<SpreadsheetTable>,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget): Immutable<PivotSource> {
  budget.charge("maxCellReads", 1);
  if (source.kind !== "table" || source.tableId !== table.id) return source;
  // Reserve before cloning/sorting the schema, including empty-body tables.
  budget.charge("maxMaterializedCells", table.columns.length);
  const geometry = resolvePivotTableSourceGeometry(source.id, detachData<SpreadsheetTable>(table), grid);
  const region = createPivotRegionSource({...geometry, id: source.id, refreshPolicy: source.refreshPolicy}, grid);
  return ownData({...region, revision: source.revision});
}
