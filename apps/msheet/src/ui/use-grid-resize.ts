import { useCallback, useEffect, useRef, useState } from "react";
import type { CellDisplayResolver } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridResizeAxis, GridResizePreview } from "./grid-resize-types";
import {
  createAutoExpandedRowKey,
  createGridResizeSession,
  getGridResizeClientPos,
  getGridResizeCursor,
  type GridResizeSession,
  updateGridResizeSession,
} from "./grid-resize-model";
import {
  getGridAutoFitSize,
  recomputeAutoExpandedRowHeights as recomputeAutoExpandedRowHeightsForSheet,
} from "./grid-resize-measurement";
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
  resizePreview: GridResizePreview | null;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
  onRowResizeAutoFit: (row: number) => void;
} {
  const resizeSessionRef = useRef<GridResizeSession | null>(null);
  const autoExpandedRowBaseHeightsRef = useRef(new Map<string, number>());
  const [resizePreview, setResizePreview] = useState<GridResizePreview | null>(null);
  const resizeStore = useGridResizeStoreBridge();

  const clearAutoExpandedRow = useCallback((sheetId: string, row: number) => {
    autoExpandedRowBaseHeightsRef.current.delete(createAutoExpandedRowKey(sheetId, row));
  }, []);

  const getResizeTargetIndexes = useCallback((axis: GridResizeAxis, index: number) => {
    return resizeStore.getResizeTargetIndexes(axis, index, rows, cols);
  }, [cols, resizeStore, rows]);

  const updateResizePreview = useCallback((clientPos: number) => {
    const session = resizeSessionRef.current;
    if (!session) return;

    setResizePreview(updateGridResizeSession(session, clientPos));
  }, []);

  const finishResizeDrag = useCallback((commit: boolean) => {
    const session = resizeSessionRef.current;
    if (!session) return;

    if (commit) {
      if (session.axis === "column") {
        resizeStore.setColumnWidths(session.targetIndexes, session.currentSize);
      } else {
        const sheetId = resizeStore.getActiveSheetId();
        for (const index of session.targetIndexes) {
          clearAutoExpandedRow(sheetId, index);
        }
        resizeStore.setRowHeights(session.targetIndexes, session.currentSize);
      }
    }

    resizeSessionRef.current = null;
    setResizePreview(null);
  }, [clearAutoExpandedRow, resizeStore]);

  const startResizeDrag = useCallback(
    (axis: GridResizeAxis, index: number, startClientPos: number, startSize: number) => {
      const targetIndexes = getResizeTargetIndexes(axis, index);
      const session = createGridResizeSession(
        axis,
        index,
        targetIndexes,
        startClientPos,
        startSize,
      );
      resizeSessionRef.current = session;
      setResizePreview(updateGridResizeSession(session, startClientPos));
    },
    [getResizeTargetIndexes],
  );

  const getAutoFitSize = useCallback((axis: GridResizeAxis, index: number) => {
    return getGridAutoFitSize({
      axis,
      index,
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
      layout,
      rows,
      cols,
      rowHeights,
      autoExpandedRowBaseHeights: autoExpandedRowBaseHeightsRef.current,
      resolveMeasuredDisplay,
      setRowHeight: resizeStore.setRowHeight,
    });
  }, [cols, layout, resizeStore, resolveMeasuredDisplay, rows]);

  useEffect(() => {
    if (!resizePreview) return;

    const handleWindowMouseMove = (event: MouseEvent) => {
      event.preventDefault();
      updateResizePreview(getGridResizeClientPos(resizePreview.axis, event));
    };

    const handleWindowMouseUp = () => {
      finishResizeDrag(true);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        finishResizeDrag(false);
      }
    };

    const handleWindowBlur = () => {
      finishResizeDrag(false);
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);
    window.addEventListener("blur", handleWindowBlur);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
      window.removeEventListener("blur", handleWindowBlur);
    };
  }, [finishResizeDrag, resizePreview, updateResizePreview]);

  useEffect(() => {
    if (!resizePreview) return;

    const root = document.documentElement;
    const body = document.body;
    const cursor = getGridResizeCursor(resizePreview.axis);
    const previousRootCursor = root.style.cursor;
    const previousBodyCursor = body.style.cursor;
    const previousBodyUserSelect = body.style.userSelect;

    root.style.cursor = cursor;
    body.style.cursor = cursor;
    body.style.userSelect = "none";

    return () => {
      root.style.cursor = previousRootCursor;
      body.style.cursor = previousBodyCursor;
      body.style.userSelect = previousBodyUserSelect;
    };
  }, [resizePreview]);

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

  const onColumnResizeStart = useCallback((col: number, startClientX: number, startWidth: number) => {
    startResizeDrag("column", col, startClientX, startWidth);
  }, [startResizeDrag]);

  const onColumnResizeAutoFit = useCallback((col: number) => {
    autoFitResize("column", col);
  }, [autoFitResize]);

  const onRowResizeStart = useCallback((row: number, startClientY: number, startHeight: number) => {
    startResizeDrag("row", row, startClientY, startHeight);
  }, [startResizeDrag]);

  const onRowResizeAutoFit = useCallback((row: number) => {
    autoFitResize("row", row);
  }, [autoFitResize]);

  return {
    resizePreview,
    onColumnResizeStart,
    onColumnResizeAutoFit,
    onRowResizeStart,
    onRowResizeAutoFit,
  };
}
