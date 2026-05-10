import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createGridInteractionController,
  type TableResizeDragController,
  type TableResizeDragModel,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridSheetPointResolver } from "./use-grid-interaction-resolver";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";

const gridInteractionController = createGridInteractionController();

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
  const controllerRef = useRef<TableResizeDragController | null>(null);
  const dragRef = useRef<TableResizeDragModel | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);

  const updateDrag = useCallback((nextDrag: TableResizeDragModel | null) => {
    dragRef.current = nextDrag;
    setTableResizePreview(controllerRef.current?.getPreview(nextDrag) ?? null);
  }, []);

  const startTableResizeDrag = useCallback((table: SpreadsheetTable) => {
    const controller = gridInteractionController.createTableResizeDrag({
      layout,
      table,
    });
    controllerRef.current = controller;
    gridRef.current?.focus();
    updateDrag(controller.start());
    setIsDragging(true);
    return true;
  }, [gridRef, layout, updateDrag]);

  useEffect(() => {
    if (!isDragging) return;

    const previousBodyCursor = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";

    const getNextDrag = (event: MouseEvent): TableResizeDragModel | null => {
      const controller = controllerRef.current;
      const drag = dragRef.current;
      if (!controller || !drag) return null;

      const point = getSheetPointFromPoint(event.clientX, event.clientY);
      return controller.update({
        model: drag,
        target: point,
      });
    };

    const stopDrag = (commit: boolean, event?: MouseEvent) => {
      const controller = controllerRef.current;
      const drag = dragRef.current;
      if (!controller || !drag) return;

      const point = event ? getSheetPointFromPoint(event.clientX, event.clientY) : null;
      const result = controller.stop({
        commit,
        model: drag,
        target: point,
      });
      if (result.intent) {
        resizeTable(result.intent.preview.tableId, result.intent.preview.bounds);
      }

      controllerRef.current = null;
      updateDrag(result.model);
      setIsDragging(false);
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      const nextDrag = getNextDrag(event);
      updateDrag(nextDrag);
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
    isDragging,
    resizeTable,
    updateDrag,
  ]);

  return {
    tableResizePreview,
    startTableResizeDrag,
  };
}
