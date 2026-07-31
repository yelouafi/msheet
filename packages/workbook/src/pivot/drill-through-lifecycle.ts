import type { NumericBackend } from "@msheet/core/numeric";
import type { SpreadsheetDocumentState } from "../document-state";
import {
  canResolvePivotDrillThrough,
  resolvePivotDrillThrough,
  type PivotDrillThroughResult,
  type PivotTableSourceSnapshot,
} from "./drill-through";
import type { PivotTabularLayoutCell } from "./layout";
import type {
  PivotTableId,
  PivotTableResultState,
} from "./report";

export interface PivotDrillThroughCellMatch {
  pivotTableId: PivotTableId;
  cell: PivotTabularLayoutCell;
}

interface PivotDrillThroughLifecycleContext {
  document: SpreadsheetDocumentState;
  resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>;
  sourceSnapshots: ReadonlyMap<PivotTableId, PivotTableSourceSnapshot>;
  locale: string | undefined;
  numericBackend: NumericBackend;
  findGeneratedCell(
    sheetId: string,
    row: number,
    col: number,
  ): PivotDrillThroughCellMatch | null;
}

export function getPivotDetailsAtCell(
  context: PivotDrillThroughLifecycleContext,
  sheetId: string,
  row: number,
  col: number,
): PivotDrillThroughResult {
  const match = context.findGeneratedCell(sheetId, row, col);
  if (!match) {
    return {
      ok: false,
      error: {
        code: "missingPivotTable",
        message: "The selected cell is not inside a generated PivotTable region.",
      },
    };
  }
  const pivotTable = context.document.pivotTables[match.pivotTableId];
  if (!pivotTable) {
    return {
      ok: false,
      error: {
        code: "missingPivotTable",
        message: `PivotTable "${match.pivotTableId}" does not exist.`,
        pivotTableId: match.pivotTableId,
      },
    };
  }
  return resolvePivotDrillThrough(
    pivotTable,
    context.resultStates.get(pivotTable.id),
    context.sourceSnapshots.get(pivotTable.id),
    match.cell,
    {
      locale: context.locale,
      numericBackend: context.numericBackend,
    },
  );
}

export function canShowPivotDetailsAtCell(
  context: PivotDrillThroughLifecycleContext,
  sheetId: string,
  row: number,
  col: number,
): boolean {
  const match = context.findGeneratedCell(sheetId, row, col);
  if (!match || !context.document.pivotTables[match.pivotTableId]) return false;
  return canResolvePivotDrillThrough(
    context.resultStates.get(match.pivotTableId),
    context.sourceSnapshots.get(match.pivotTableId),
    match.cell,
    context.numericBackend,
  );
}
