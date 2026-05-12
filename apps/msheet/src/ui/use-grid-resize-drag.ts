import {
  useMemo,
  useRef,
  useState,
} from "react";
import type { GridResizeAxis, GridResizePreview } from "./grid-resize-types";
import {
  createGridResizeDragController,
  type GridResizeCommitIntent,
  type GridResizeDragActions,
  type GridResizeDragController,
} from "./spreadsheet-ui-renderer";
import type { GridResizeStoreBridge } from "./use-grid-resize-store-bridge";
import type { GridRootWindowDragController } from "./use-grid-root-interaction-system";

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
  resizeDragController: GridRootWindowDragController;
  resizePreview: GridResizePreview | null;
  startResizeDrag: (
    axis: GridResizeAxis,
    index: number,
    startClientPos: number,
    startSize: number,
  ) => void;
} {
  const [resizePreview, setResizePreview] = useState<GridResizePreview | null>(null);
  const controllerContextRef = useRef({
    clearAutoExpandedRow,
    getResizeTargetIndexes,
    resizeStore,
    setResizePreview,
  });
  controllerContextRef.current = {
    clearAutoExpandedRow,
    getResizeTargetIndexes,
    resizeStore,
    setResizePreview,
  };
  const resizeController = useMemo<GridResizeDragController<
    MouseEvent,
    KeyboardEvent
  >>(
    () => createGridResizeDragController({
      getActions: () => createGridResizeDragActions(controllerContextRef.current),
    }),
    [],
  );

  return {
    finishResizeDrag: resizeController.finishResizeDrag,
    resizeDragController: {
      onWindowBlur: resizeController.onWindowBlur,
      onWindowKeyDown: resizeController.onWindowKeyDown,
      onWindowMouseMove: resizeController.onWindowMouseMove,
      onWindowMouseUp: resizeController.onWindowMouseUp,
    },
    resizePreview,
    startResizeDrag: resizeController.startResizeDrag,
  };
}

function createGridResizeDragActions({
  clearAutoExpandedRow,
  getResizeTargetIndexes,
  resizeStore,
  setResizePreview,
}: {
  clearAutoExpandedRow: (sheetId: string, row: number) => void;
  getResizeTargetIndexes: (axis: GridResizeAxis, index: number) => number[];
  resizeStore: GridResizeStoreBridge;
  setResizePreview: (preview: GridResizePreview | null) => void;
}): GridResizeDragActions {
  return {
    commitResize: (intent: GridResizeCommitIntent) => {
      if (intent.axis === "column") {
        resizeStore.setColumnWidths(intent.targetIndexes, intent.size);
        return;
      }

      const sheetId = resizeStore.getActiveSheetId();
      for (const index of intent.targetIndexes) {
        clearAutoExpandedRow(sheetId, index);
      }
      resizeStore.setRowHeights(intent.targetIndexes, intent.size);
    },
    getResizeTargetIndexes,
    setResizePreview,
  };
}
