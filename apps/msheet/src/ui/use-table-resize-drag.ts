import {
  useCallback,
  useEffect,
  useMemo,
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
} {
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
  const [isDragging, setIsDragging] = useState(false);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);

  const startTableResizeDrag = useCallback((table: SpreadsheetTable) => {
    const controller = gridInteractionController.createTableResizeDrag({
      layout,
      table,
    });
    gridRef.current?.focus();
    setTableResizePreview(dragSession.start(controller).preview);
    setIsDragging(true);
    return true;
  }, [dragSession, gridRef, layout]);

  useEffect(() => {
    if (!isDragging) return;

    const previousBodyCursor = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";

    const updateDrag = (event: MouseEvent) => {
      const point = getSheetPointFromPoint(event.clientX, event.clientY);
      const snapshot = dragSession.update(point);
      if (!snapshot) {
        setIsDragging(false);
        return;
      }

      setTableResizePreview(snapshot.preview);
    };

    const stopDrag = (commit: boolean, event?: MouseEvent) => {
      const point = event ? getSheetPointFromPoint(event.clientX, event.clientY) : null;
      const result = dragSession.stop({
        commit,
        target: point,
      });
      if (!result) return;

      if (result.intent) {
        resizeTable(result.intent.preview.tableId, result.intent.preview.bounds);
      }

      setTableResizePreview(result.preview);
      setIsDragging(result.active);
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      updateDrag(event);
    };

    const handleWindowMouseUp = (event: MouseEvent) => {
      stopDrag(true, event);
    };

    const handleWindowKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        stopDrag(false);
      }
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", handleWindowMouseUp);
    document.addEventListener("keydown", handleWindowKeyDown);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", handleWindowMouseUp);
      document.removeEventListener("keydown", handleWindowKeyDown);
      document.body.style.cursor = previousBodyCursor;
    };
  }, [
    getSheetPointFromPoint,
    dragSession,
    isDragging,
    resizeTable,
  ]);

  return {
    tableResizePreview,
    startTableResizeDrag,
  };
}
