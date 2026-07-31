import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type { SpreadsheetDocumentState } from "../document-state";
import {
  clonePivotGeneratedRegion,
  clonePivotTabularLayoutCell,
} from "./layout";
import { normalizePivotStyleOptions, type PivotStyleOptions } from "./types";
import type {
  PivotGeneratedRegion,
  PivotTabularLayoutCell,
} from "./layout";
import type { PivotTableId, PivotTableResultState } from "./report";

export interface PivotGeneratedCellMatch {
  pivotTableId: PivotTableId;
  cell: PivotTabularLayoutCell;
  headerRowCount: number;
  region: PivotGeneratedRegion;
  rowHeaderColumnCount: number;
  style: PivotStyleOptions;
}

export function findPivotGeneratedCell(
  document: SpreadsheetDocumentState,
  resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>,
  sheetId: string,
  row: number,
  col: number,
): PivotGeneratedCellMatch | null {
  for (const [pivotTableId, resultState] of resultStates) {
    const { layout, region } = resultState;
    if (!layout || !region || region.sheetId !== sheetId) continue;
    if (
      row < region.range.start.row
      || row > region.range.end.row
      || col < region.range.start.col
      || col > region.range.end.col
    ) {
      continue;
    }
    const rowOffset = row - region.anchor.row;
    const colOffset = col - region.anchor.col;
    const cell = layout.cells[rowOffset * layout.width + colOffset];
    if (!cell) continue;
    const pivotTable = document.pivotTables[pivotTableId];
    if (!pivotTable) continue;
    return {
      pivotTableId,
      cell: clonePivotTabularLayoutCell(cell),
      headerRowCount: layout.headerRowCount,
      region: clonePivotGeneratedRegion(region),
      rowHeaderColumnCount: layout.rowHeaderColumnCount,
      style: normalizePivotStyleOptions(pivotTable.definition.style),
    };
  }
  return null;
}

export function hasPivotGeneratedRegionIntersection(
  resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>,
  sheetId: string,
  bounds: RectBounds,
): boolean {
  const normalized = normalizeBounds(bounds);
  for (const resultState of resultStates.values()) {
    const region = resultState.region;
    if (!region || region.sheetId !== sheetId) continue;
    if (doBoundsIntersect(normalized, normalizeBounds(region.range))) return true;
  }
  return false;
}
