import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createGridDragLifecycleSession,
  gridInteractionController,
  type GridDragLifecycleSession,
  type SheetPoint,
  type TableResizeDragCommitIntent,
  type TableResizeDragModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridSheetPointResolver } from "./use-grid-interaction-resolver";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import type { GridRootWindowDragController } from "./use-grid-root-controller";

interface UseTableResizeDragOptions {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

export function useTableResizeDrag({
  getSheetPointFromPoint,
  gridRef,
  layout,
}: UseTableResizeDragOptions): {
  tableResizePreview: TableResizePreview | null;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
} & GridRootWindowDragController {
  const resizeTable = useSpreadsheetStore((state) => state.resizeTable);
  const dragSession = useMemo<GridDragLifecycleSession<
    TableResizeDragModel,
    SheetPoint,
    TableResizePreview,
    TableResizeDragCommitIntent
  >>(
    () => createGridDragLifecycleSession(),
    [],
  );
  const isDraggingRef = useRef(false);
  const previousBodyCursorRef = useRef<string | null>(null);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);

  const startTableResizeDrag = useCallback((table: SpreadsheetTable) => {
    const controller = gridInteractionController.createTableResizeDrag({
      layout,
      table,
    });
    gridRef.current?.focus();
    setTableResizePreview(dragSession.start(controller).preview);
    if (!isDraggingRef.current) {
      previousBodyCursorRef.current = document.body.style.cursor;
      document.body.style.cursor = "nwse-resize";
    }
    isDraggingRef.current = true;
    return true;
  }, [dragSession, gridRef, layout]);

  const restoreBodyCursor = useCallback(() => {
    if (previousBodyCursorRef.current === null) return;

    document.body.style.cursor = previousBodyCursorRef.current;
    previousBodyCursorRef.current = null;
  }, []);

  useEffect(() => {
    return () => {
      restoreBodyCursor();
    };
  }, [restoreBodyCursor]);

  const onWindowMouseMove = useCallback((event: MouseEvent) => {
    if (!isDraggingRef.current) return;

    const point = getSheetPointFromPoint(event.clientX, event.clientY);
    const snapshot = dragSession.update(point);
    if (!snapshot) {
      isDraggingRef.current = false;
      restoreBodyCursor();
      return;
    }

    setTableResizePreview(snapshot.preview);
  }, [dragSession, getSheetPointFromPoint, restoreBodyCursor]);

  const stopDrag = useCallback((commit: boolean, event?: MouseEvent) => {
    if (!isDraggingRef.current) return;

    const point = event ? getSheetPointFromPoint(event.clientX, event.clientY) : null;
    const result = dragSession.stop({
      commit,
      target: point,
    });
    if (!result) {
      isDraggingRef.current = false;
      setTableResizePreview(null);
      restoreBodyCursor();
      return;
    }

    if (result.intent) {
      resizeTable(result.intent.preview.tableId, result.intent.preview.bounds);
    }

    setTableResizePreview(result.preview);
    isDraggingRef.current = result.active;
    if (!result.active) {
      restoreBodyCursor();
    }
  }, [
    getSheetPointFromPoint,
    dragSession,
    resizeTable,
    restoreBodyCursor,
  ]);

  const onWindowMouseUp = useCallback((event: MouseEvent) => {
    stopDrag(true, event);
  }, [stopDrag]);

  const onWindowKeyDown = useCallback((event: KeyboardEvent) => {
    if (!isDraggingRef.current || event.key !== "Escape") return;
    stopDrag(false);
  }, [stopDrag]);

  return {
    onWindowKeyDown,
    onWindowMouseMove,
    onWindowMouseUp,
    tableResizePreview,
    startTableResizeDrag,
  };
}
