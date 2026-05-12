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
  createGridTableResizeDragController,
  type GridTableResizeDragActions,
  type GridTableResizeDragController,
  type TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridSheetPointResolver } from "./use-grid-interaction-resolver";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import type { GridRootWindowDragController } from "./use-grid-root-interaction-system";

interface UseTableResizeDragOptions {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

interface TableResizeDragControllerContext {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  resizeTable: ReturnType<typeof useSpreadsheetStore.getState>["resizeTable"];
  restoreBodyCursor: () => void;
  setBodyResizeCursor: () => void;
  setTableResizePreview: (preview: TableResizePreview | null) => void;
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
  const previousBodyCursorRef = useRef<string | null>(null);
  const [tableResizePreview, setTableResizePreview] = useState<TableResizePreview | null>(null);
  const setBodyResizeCursor = useCallback(() => {
    if (previousBodyCursorRef.current !== null) return;

    previousBodyCursorRef.current = document.body.style.cursor;
    document.body.style.cursor = "nwse-resize";
  }, []);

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
  const controllerContextRef = useRef<TableResizeDragControllerContext>({
    getSheetPointFromPoint,
    gridRef,
    layout,
    restoreBodyCursor,
    resizeTable,
    setBodyResizeCursor,
    setTableResizePreview,
  });
  controllerContextRef.current = {
    getSheetPointFromPoint,
    gridRef,
    layout,
    restoreBodyCursor,
    resizeTable,
    setBodyResizeCursor,
    setTableResizePreview,
  };
  const tableResizeController = useMemo<GridTableResizeDragController<
    MouseEvent,
    KeyboardEvent
  >>(
    () => createGridTableResizeDragController({
      getActions: () => createTableResizeDragActions(controllerContextRef.current),
      getLayout: () => controllerContextRef.current.layout,
      getSheetPointFromPoint: () => controllerContextRef.current.getSheetPointFromPoint,
    }),
    [],
  );

  return {
    onWindowKeyDown: tableResizeController.onWindowKeyDown,
    onWindowMouseMove: tableResizeController.onWindowMouseMove,
    onWindowMouseUp: tableResizeController.onWindowMouseUp,
    tableResizePreview,
    startTableResizeDrag: tableResizeController.startTableResizeDrag,
  };
}

function createTableResizeDragActions({
  gridRef,
  resizeTable,
  restoreBodyCursor,
  setBodyResizeCursor,
  setTableResizePreview,
}: TableResizeDragControllerContext): GridTableResizeDragActions {
  return {
    beginTableResizeDrag: setBodyResizeCursor,
    commitTableResize: resizeTable,
    endTableResizeDrag: restoreBodyCursor,
    focusGrid: () => {
      gridRef.current?.focus();
    },
    setTableResizePreview,
  };
}
