import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  getTableBounds,
  getTableResizeBoundsForSheetPoint,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridSheetPointResolver } from "./use-grid-interaction-resolver";
import type {
  RectBounds,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

interface UseTableResizeDragOptions {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

interface TableResizeDragState {
  tableId: string;
  bounds: RectBounds;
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
  const dragRef = useRef<TableResizeDragState | null>(null);
  const previewRef = useRef<TableResizePreview | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);

  const updatePreview = useCallback((preview: TableResizePreview | null) => {
    previewRef.current = preview;
    setTableResizePreview(preview);
  }, []);

  const startTableResizeDrag = useCallback((table: SpreadsheetTable) => {
    const bounds = getTableBounds(table);
    dragRef.current = {
      tableId: table.id,
      bounds,
    };
    gridRef.current?.focus();
    updatePreview({ tableId: table.id, bounds });
    setIsDragging(true);
    return true;
  }, [gridRef, updatePreview]);

  useEffect(() => {
    if (!isDragging) return;

    const previousBodyCursor = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";

    const getNextPreview = (event: MouseEvent): TableResizePreview | null => {
      const drag = dragRef.current;
      if (!drag) return null;

      const point = getSheetPointFromPoint(event.clientX, event.clientY);
      if (!point) return previewRef.current;

      return {
        tableId: drag.tableId,
        bounds: getTableResizeBoundsForSheetPoint(layout, drag.bounds, point.x, point.y),
      };
    };

    const stopDrag = (commit: boolean, event?: MouseEvent) => {
      const nextPreview = event ? getNextPreview(event) : previewRef.current;
      if (commit && nextPreview) {
        resizeTable(nextPreview.tableId, nextPreview.bounds);
      }

      dragRef.current = null;
      updatePreview(null);
      setIsDragging(false);
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      updatePreview(getNextPreview(event));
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
