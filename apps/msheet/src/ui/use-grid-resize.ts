import { useCallback } from "react";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  GridRuntimeHeaderResizeCommitIntent,
} from "./spreadsheet-ui-renderer";
import type { GridResizeAxis } from "./grid-resize-types";
import { useGridAutoExpandedRows, useGridResizeAutofit } from "./use-grid-resize-autofit";
import { useGridResizeStoreBridge } from "./use-grid-resize-store-bridge";

interface UseGridResizeOptions {
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  activeSheetId: string;
  activeSheetCellsKey: string;
  activeSheetColumnWidthsKey: string;
  activeSheetHiddenColumnsKey: string;
  activeSheetHiddenRowsKey: string;
  activeSheetMergesKey: string;
  fontVersion: number;
  resolveMeasuredDisplay: CellDisplayResolver;
}

export function useGridResize({
  layout,
  rows,
  cols,
  activeSheetId,
  activeSheetCellsKey,
  activeSheetColumnWidthsKey,
  activeSheetHiddenColumnsKey,
  activeSheetHiddenRowsKey,
  activeSheetMergesKey,
  fontVersion,
  resolveMeasuredDisplay,
}: UseGridResizeOptions): {
  onBeforeResizeCommit: (intent: GridRuntimeHeaderResizeCommitIntent) => void;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeAutoFit: (row: number) => void;
} {
  const resizeStore = useGridResizeStoreBridge();
  const {
    autoExpandedRowBaseHeights,
    clearAutoExpandedRow,
  } = useGridAutoExpandedRows();

  const getResizeTargetIndexes = useCallback((axis: GridResizeAxis, index: number) => {
    return resizeStore.getResizeTargetIndexes(axis, index, rows, cols);
  }, [cols, resizeStore, rows]);

  const {
    onColumnResizeAutoFit,
    onRowResizeAutoFit,
  } = useGridResizeAutofit({
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    autoExpandedRowBaseHeights,
    clearAutoExpandedRow,
    cols,
    fontVersion,
    getResizeTargetIndexes,
    layout,
    resizeStore,
    resolveMeasuredDisplay,
    rows,
  });

  const onBeforeResizeCommit = useCallback((intent: GridRuntimeHeaderResizeCommitIntent) => {
    if (intent.axis !== "row") return;

    const sheetId = resizeStore.getActiveSheetId();
    for (const row of intent.targetIndexes) {
      clearAutoExpandedRow(sheetId, row);
    }
  }, [
    clearAutoExpandedRow,
    resizeStore,
  ]);

  return {
    onBeforeResizeCommit,
    onColumnResizeAutoFit,
    onRowResizeAutoFit,
  };
}
