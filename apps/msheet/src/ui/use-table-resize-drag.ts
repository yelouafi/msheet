import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  COL_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
} from "./layout/grid-constants";
import {
  getSheetPointFromSurfacePoint,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type {
  RectBounds,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import {
  getTableBounds,
  getTableResizeBoundsForSheetPoint,
  type TableResizePreview,
} from "./table-resize-overlay-model";

interface UseTableResizeDragOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

interface TableResizeDragState {
  tableId: string;
  bounds: RectBounds;
}

export function useTableResizeDrag({
  gridRef,
  layout,
  renderTransaction,
}: UseTableResizeDragOptions): {
  tableResizePreview: TableResizePreview | null;
  onTableResizeHandleMouseDown: (
    table: SpreadsheetTable,
    event: ReactMouseEvent<HTMLDivElement>,
  ) => void;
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

  const onTableResizeHandleMouseDown = useCallback((
    table: SpreadsheetTable,
    event: ReactMouseEvent<HTMLDivElement>,
  ) => {
    if (event.button !== 0) return;

    event.preventDefault();
    event.stopPropagation();

    const bounds = getTableBounds(table);
    dragRef.current = {
      tableId: table.id,
      bounds,
    };
    gridRef.current?.focus();
    updatePreview({ tableId: table.id, bounds });
    setIsDragging(true);
  }, [gridRef, updatePreview]);

  useEffect(() => {
    if (!isDragging) return;

    const previousBodyCursor = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";

    const getNextPreview = (event: MouseEvent): TableResizePreview | null => {
      const drag = dragRef.current;
      if (!drag) return null;

      const point = getSheetPointFromClientPoint(
        gridRef.current,
        event.clientX,
        event.clientY,
        renderTransaction,
      );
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
  }, [gridRef, isDragging, layout, renderTransaction, resizeTable, updatePreview]);

  return {
    tableResizePreview,
    onTableResizeHandleMouseDown,
  };
}

function getSheetPointFromClientPoint(
  grid: HTMLDivElement | null,
  clientX: number,
  clientY: number,
  renderTransaction: GridRenderTransaction,
): { x: number; y: number } | null {
  if (!grid) return null;
  const rect = grid.getBoundingClientRect();
  return getSheetPointFromSurfacePoint(
    renderTransaction,
    clientX - rect.left - ROW_HEADER_WIDTH,
    clientY - rect.top - COL_HEADER_HEIGHT,
    {
      viewport: {
        scrollLeft: grid.scrollLeft,
        scrollTop: grid.scrollTop,
      },
    },
  );
}
