import { useCallback } from "react";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridResizeAxis, GridResizePreview } from "./grid-resize-types";
import { useGridAutoExpandedRows, useGridResizeAutofit } from "./use-grid-resize-autofit";
import { useGridResizeCursorEffect } from "./use-grid-resize-cursor-effect";
import { useGridResizeDrag } from "./use-grid-resize-drag";
import { useGridResizeGlobalEvents } from "./use-grid-resize-global-events";
import { useGridResizeStoreBridge } from "./use-grid-resize-store-bridge";
import type { GridRootWindowDragController } from "./use-grid-root-controller";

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
  resizeDragController: GridRootWindowDragController;
  resizePreview: GridResizePreview | null;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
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
    finishResizeDrag,
    resizePreview,
    startResizeDrag,
    updateResizePreview,
  } = useGridResizeDrag({
    clearAutoExpandedRow,
    getResizeTargetIndexes,
    resizeStore,
  });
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
    finishResizeDrag,
    fontVersion,
    getResizeTargetIndexes,
    layout,
    resizeStore,
    resolveMeasuredDisplay,
    rows,
  });

  const resizeDragController = useGridResizeGlobalEvents({
    finishResizeDrag,
    resizePreview,
    updateResizePreview,
  });
  useGridResizeCursorEffect(resizePreview);

  const onColumnResizeStart = useCallback((col: number, startClientX: number, startWidth: number) => {
    startResizeDrag("column", col, startClientX, startWidth);
  }, [startResizeDrag]);

  const onRowResizeStart = useCallback((row: number, startClientY: number, startHeight: number) => {
    startResizeDrag("row", row, startClientY, startHeight);
  }, [startResizeDrag]);

  return {
    resizeDragController,
    resizePreview,
    onColumnResizeStart,
    onColumnResizeAutoFit,
    onRowResizeStart,
    onRowResizeAutoFit,
  };
}
