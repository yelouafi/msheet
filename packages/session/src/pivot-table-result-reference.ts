import type { RectBounds } from "@msheet/core/bounds";
import type { PivotTableResultReference } from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";

export function getPivotTableResultReferenceForBounds(
  engine: SpreadsheetEngine,
  sheetId: string,
  bounds: RectBounds,
): PivotTableResultReference | null {
  for (const pivotTable of Object.values(engine.getPivotTables())) {
    if (pivotTable.sheetId !== sheetId) continue;
    const region = engine.getPivotTableResultState(pivotTable.id)?.region;
    if (
      region
      && region.range.start.row === bounds.topLeft.row
      && region.range.start.col === bounds.topLeft.col
      && region.range.end.row === bounds.bottomRight.row
      && region.range.end.col === bounds.bottomRight.col
    ) {
      return {
        kind: "pivotTableResult",
        pivotTableId: pivotTable.id,
      };
    }
  }
  return null;
}
