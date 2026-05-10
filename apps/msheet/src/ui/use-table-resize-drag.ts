import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createTableResizeDragModel,
  updateTableResizeDragModel,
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
  const dragRef = useRef<TableResizeDragModel | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);

  const updatePreview = useCallback((preview: TableResizePreview | null) => {
    setTableResizePreview(preview);
  }, []);

  const startTableResizeDrag = useCallback((table: SpreadsheetTable) => {
    const drag = createTableResizeDragModel(table);
    dragRef.current = drag;
    gridRef.current?.focus();
    updatePreview(drag.preview);
    setIsDragging(true);
    return true;
  }, [gridRef, updatePreview]);

  useEffect(() => {
    if (!isDragging) return;

    const previousBodyCursor = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";

    const getNextDrag = (event: MouseEvent): TableResizeDragModel | null => {
      const drag = dragRef.current;
      if (!drag) return null;

      const point = getSheetPointFromPoint(event.clientX, event.clientY);
      return updateTableResizeDragModel({
        layout,
        model: drag,
        sheetPoint: point,
      });
    };

    const stopDrag = (commit: boolean, event?: MouseEvent) => {
      const nextDrag = event ? getNextDrag(event) : dragRef.current;
      if (commit && nextDrag) {
        resizeTable(nextDrag.preview.tableId, nextDrag.preview.bounds);
      }

      dragRef.current = null;
      updatePreview(null);
      setIsDragging(false);
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      const nextDrag = getNextDrag(event);
      dragRef.current = nextDrag;
      updatePreview(nextDrag?.preview ?? null);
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
    layout,
    resizeTable,
    updatePreview,
  ]);

  return {
    tableResizePreview,
    startTableResizeDrag,
  };
}
