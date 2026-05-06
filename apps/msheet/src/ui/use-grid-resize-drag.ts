import { useCallback, useRef, useState } from "react";
import type { GridResizeAxis, GridResizePreview } from "./grid-resize-types";
import {
  createGridResizeSession,
  type GridResizeSession,
  updateGridResizeSession,
} from "./grid-resize-model";
import type { GridResizeStoreBridge } from "./use-grid-resize-store-bridge";

interface UseGridResizeDragOptions {
  clearAutoExpandedRow: (sheetId: string, row: number) => void;
  getResizeTargetIndexes: (axis: GridResizeAxis, index: number) => number[];
  resizeStore: GridResizeStoreBridge;
}

export function useGridResizeDrag({
  clearAutoExpandedRow,
  getResizeTargetIndexes,
  resizeStore,
}: UseGridResizeDragOptions): {
  finishResizeDrag: (commit: boolean) => void;
  resizePreview: GridResizePreview | null;
  startResizeDrag: (
    axis: GridResizeAxis,
    index: number,
    startClientPos: number,
    startSize: number,
  ) => void;
  updateResizePreview: (clientPos: number) => void;
} {
  const resizeSessionRef = useRef<GridResizeSession | null>(null);
  const [resizePreview, setResizePreview] = useState<GridResizePreview | null>(null);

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

  return {
    finishResizeDrag,
    resizePreview,
    startResizeDrag,
    updateResizePreview,
  };
}
