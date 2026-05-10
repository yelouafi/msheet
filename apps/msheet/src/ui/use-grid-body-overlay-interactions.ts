import {
  useCallback,
  useState,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import {
  hitTestGridInteraction,
  type GridInteractionHit,
  type TableResizePreview,
} from "@msheet/renderer";
import { getGridClientPoint } from "./grid-client-point";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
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

type OverlayHit = Extract<GridInteractionHit, { kind: "fill-handle" | "table-resize" }>;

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

    const point = getGridClientPoint(grid, clientX, clientY);
    const hit = hitTestGridInteraction({
      fillHandle: fillModel.editingCell ? false : {
        selection: fillModel.selection,
      },
      layout,
      point,
      renderTransaction,
      tableResize: tableResizeModel.editingCell ? false : {
        activeCell: tableResizeModel.activeCell,
        activeSheetId: tableResizeModel.activeSheetId,
        preview: tableResizePreview,
        tables: tableResizeModel.tables,
      },
    });
    return hit?.kind === "table-resize" || hit?.kind === "fill-handle" ? hit : null;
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

    if (hit.kind === "table-resize") {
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
