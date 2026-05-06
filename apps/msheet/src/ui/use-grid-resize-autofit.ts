import { useCallback, useEffect, useRef } from "react";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridResizeAxis } from "./grid-resize-types";
import { createAutoExpandedRowKey } from "./grid-resize-model";
import {
  getGridAutoFitSize,
  recomputeAutoExpandedRowHeights as recomputeAutoExpandedRowHeightsForSheet,
} from "./grid-resize-measurement";
import type { GridResizeStoreBridge } from "./use-grid-resize-store-bridge";

interface UseGridAutoExpandedRowsResult {
  autoExpandedRowBaseHeights: Map<string, number>;
  clearAutoExpandedRow: (sheetId: string, row: number) => void;
}

interface UseGridResizeAutofitOptions {
  activeSheetCellsKey: string;
  activeSheetColumnWidthsKey: string;
  activeSheetHiddenColumnsKey: string;
  activeSheetHiddenRowsKey: string;
  activeSheetId: string;
  activeSheetMergesKey: string;
  autoExpandedRowBaseHeights: Map<string, number>;
  clearAutoExpandedRow: (sheetId: string, row: number) => void;
  cols: number;
  finishResizeDrag: (commit: boolean) => void;
  fontVersion: number;
  getResizeTargetIndexes: (axis: GridResizeAxis, index: number) => number[];
  layout: GridLayoutMetrics;
  resizeStore: GridResizeStoreBridge;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
}

export function useGridAutoExpandedRows(): UseGridAutoExpandedRowsResult {
  const autoExpandedRowBaseHeightsRef = useRef(new Map<string, number>());
  const clearAutoExpandedRow = useCallback((sheetId: string, row: number) => {
    autoExpandedRowBaseHeightsRef.current.delete(createAutoExpandedRowKey(sheetId, row));
  }, []);

  return {
    autoExpandedRowBaseHeights: autoExpandedRowBaseHeightsRef.current,
    clearAutoExpandedRow,
  };
}

export function useGridResizeAutofit({
  activeSheetCellsKey,
  activeSheetColumnWidthsKey,
  activeSheetHiddenColumnsKey,
  activeSheetHiddenRowsKey,
  activeSheetId,
  activeSheetMergesKey,
  autoExpandedRowBaseHeights,
  clearAutoExpandedRow,
  cols,
  finishResizeDrag,
  fontVersion,
  getResizeTargetIndexes,
  layout,
  resizeStore,
  resolveMeasuredDisplay,
  rows,
}: UseGridResizeAutofitOptions): {
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeAutoFit: (row: number) => void;
} {
  const getAutoFitSize = useCallback((axis: GridResizeAxis, index: number) => {
    return getGridAutoFitSize({
      axis,
      index,
      cellReader: resizeStore.cellReader,
      layout,
      rows,
      cols,
      hasActiveSheet: resizeStore.hasActiveSheet(),
      resolveMeasuredDisplay,
    });
  }, [cols, layout, resizeStore, resolveMeasuredDisplay, rows]);

  const autoFitResize = useCallback((axis: GridResizeAxis, index: number) => {
    finishResizeDrag(false);

    const targetIndexes = getResizeTargetIndexes(axis, index);
    if (axis === "column") {
      for (const targetIndex of targetIndexes) {
        resizeStore.setColumnWidth(targetIndex, getAutoFitSize(axis, targetIndex));
      }
    } else {
      const sheetId = resizeStore.getActiveSheetId();
      for (const targetIndex of targetIndexes) {
        clearAutoExpandedRow(sheetId, targetIndex);
        resizeStore.setRowHeight(targetIndex, getAutoFitSize(axis, targetIndex));
      }
    }
  }, [clearAutoExpandedRow, finishResizeDrag, getAutoFitSize, getResizeTargetIndexes, resizeStore]);

  const recomputeAutoExpandedRowHeights = useCallback((sheetId: string) => {
    const rowHeights = resizeStore.getActiveSheetRowHeights(sheetId);
    if (!rowHeights) return;

    recomputeAutoExpandedRowHeightsForSheet({
      sheetId,
      cellReader: resizeStore.cellReader,
      layout,
      rows,
      cols,
      rowHeights,
      autoExpandedRowBaseHeights,
      resolveMeasuredDisplay,
      setRowHeight: resizeStore.setRowHeight,
    });
  }, [
    autoExpandedRowBaseHeights,
    cols,
    layout,
    resizeStore,
    resolveMeasuredDisplay,
    rows,
  ]);

  useEffect(() => {
    requestAnimationFrame(() => {
      recomputeAutoExpandedRowHeights(activeSheetId);
    });
  }, [
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    fontVersion,
    recomputeAutoExpandedRowHeights,
  ]);

  const onColumnResizeAutoFit = useCallback((col: number) => {
    autoFitResize("column", col);
  }, [autoFitResize]);

  const onRowResizeAutoFit = useCallback((row: number) => {
    autoFitResize("row", row);
  }, [autoFitResize]);

  return {
    onColumnResizeAutoFit,
    onRowResizeAutoFit,
  };
}
