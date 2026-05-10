import {
  useCallback,
  useState,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import {
  createBoundsCornerHandleModel,
  createSelectionOverlayHitModel,
  type OverlayPanePlacement,
} from "@msheet/renderer";
import type { GridLayoutMetrics, LayoutRect } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import {
  findActiveTable,
  getTableBounds,
  getTableResizeFrameBounds,
  TABLE_RESIZE_HANDLE_SIZE,
  type TableResizePreview,
} from "./table-resize-overlay-model";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

interface UseGridBodyOverlayInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview: TableResizePreview | null;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

interface OverlayHit {
  cursor: string;
  kind: "fill" | "table-resize";
  table?: SpreadsheetTable;
}

interface OverlayRectPlacement extends OverlayPanePlacement {
  rect: LayoutRect;
}

export function useGridBodyOverlayInteractions({
  gridRef,
  layout,
  renderTransaction,
  tableResizePreview,
  startFillDrag,
  startTableResizeDrag,
}: UseGridBodyOverlayInteractionsOptions): {
  bodyOverlayCursor: string | null;
  onBodyOverlayPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const fillModel = useFillHandleOverlayStoreBridge();
  const tableResizeModel = useTableResizeOverlayStoreBridge();
  const [bodyOverlayCursor, setBodyOverlayCursor] = useState<string | null>(null);

  const getHit = useCallback((clientX: number, clientY: number): OverlayHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    const point = getRootPoint(grid, clientX, clientY);
    const tableResizeHit = getTableResizeHit({
      layout,
      point,
      renderTransaction,
      tableResizeModel,
      tableResizePreview,
    });
    if (tableResizeHit) return tableResizeHit;

    return getFillHandleHit({
      fillModel,
      layout,
      point,
      renderTransaction,
    });
  }, [
    fillModel,
    gridRef,
    layout,
    renderTransaction,
    tableResizeModel,
    tableResizePreview,
  ]);

  const onBodyOverlayPointerMove = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.buttons !== 0) return;
    setBodyOverlayCursor(getHit(event.clientX, event.clientY)?.cursor ?? null);
  }, [getHit]);

  const onBodyOverlayPointerLeave = useCallback(() => {
    setBodyOverlayCursor(null);
  }, []);

  const onBodyOverlayPointerDown = useCallback((event: ReactPointerEvent<HTMLDivElement>) => {
    if (!event.isPrimary) return false;
    if (event.pointerType === "mouse" && event.button !== 0) return false;

    const hit = getHit(event.clientX, event.clientY);
    if (!hit) return false;

    event.preventDefault();
    event.stopPropagation();

    if (hit.kind === "table-resize" && hit.table) {
      return startTableResizeDrag(hit.table);
    }

    return startFillDrag();
  }, [getHit, startFillDrag, startTableResizeDrag]);

  return {
    bodyOverlayCursor,
    onBodyOverlayPointerDown,
    onBodyOverlayPointerLeave,
    onBodyOverlayPointerMove,
  };
}

function getFillHandleHit({
  fillModel,
  layout,
  point,
  renderTransaction,
}: {
  fillModel: ReturnType<typeof useFillHandleOverlayStoreBridge>;
  layout: GridLayoutMetrics;
  point: { x: number; y: number };
  renderTransaction: GridRenderTransaction;
}): OverlayHit | null {
  if (fillModel.editingCell) return null;

  const hitModel = createSelectionOverlayHitModel({
    layout,
    renderTransaction,
    selection: fillModel.selection,
  });
  if (!hitModel.canAutofill || !hitModel.fillHandleRect || !hitModel.primaryFrame) return null;

  const viewportRect = getOverlayViewportRect(renderTransaction, {
    ...hitModel.primaryFrame,
    rect: hitModel.fillHandleRect,
  });
  if (!viewportRect || !isPointInsideRect(point, viewportRect)) return null;

  return {
    cursor: "crosshair",
    kind: "fill",
  };
}

function getTableResizeHit({
  layout,
  point,
  renderTransaction,
  tableResizeModel,
  tableResizePreview,
}: {
  layout: GridLayoutMetrics;
  point: { x: number; y: number };
  renderTransaction: GridRenderTransaction;
  tableResizeModel: ReturnType<typeof useTableResizeOverlayStoreBridge>;
  tableResizePreview: TableResizePreview | null;
}): OverlayHit | null {
  if (tableResizeModel.editingCell) return null;

  const activeTable = findActiveTable(
    tableResizeModel.tables,
    tableResizeModel.activeSheetId,
    tableResizeModel.activeCell,
  );
  if (!activeTable) return null;

  const activeBounds = getTableBounds(activeTable);
  const handleBounds = tableResizePreview?.tableId === activeTable.id
    ? tableResizePreview.bounds
    : activeBounds;
  const handleModel = createBoundsCornerHandleModel({
    bounds: getTableResizeFrameBounds(activeTable, handleBounds),
    layout,
    renderTransaction,
    size: TABLE_RESIZE_HANDLE_SIZE,
  });
  if (!handleModel) return null;

  const viewportRect = getOverlayViewportRect(renderTransaction, handleModel);
  if (!viewportRect || !isPointInsideRect(point, viewportRect)) return null;

  return {
    cursor: "nwse-resize",
    kind: "table-resize",
    table: activeTable,
  };
}

function getOverlayViewportRect(
  renderTransaction: GridRenderTransaction,
  item: OverlayRectPlacement,
): LayoutRect | null {
  const stickyX = item.stickyX === true;
  const stickyY = item.stickyY === true;
  const pane = renderTransaction.cellPanes.find((candidate) =>
    candidate.frozenColumns === stickyX && candidate.frozenRows === stickyY
  );
  if (!pane) return null;

  return {
    ...item.rect,
    left: pane.viewportRect.left +
      item.rect.left -
      pane.sheetViewport.left -
      (stickyX ? item.stickyLeftOffset ?? 0 : 0),
    top: pane.viewportRect.top +
      item.rect.top -
      pane.sheetViewport.top -
      (stickyY ? item.stickyTopOffset ?? 0 : 0),
  };
}

function getRootPoint(
  grid: HTMLDivElement,
  clientX: number,
  clientY: number,
): { x: number; y: number } {
  const rect = grid.getBoundingClientRect();
  return {
    x: clientX - rect.left,
    y: clientY - rect.top,
  };
}

function isPointInsideRect(
  point: { x: number; y: number },
  rect: LayoutRect,
): boolean {
  return (
    point.x >= rect.left &&
    point.x <= rect.left + rect.width &&
    point.y >= rect.top &&
    point.y <= rect.top + rect.height
  );
}
