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
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";

interface UseGridBodyOverlayInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

type OverlayHit = Extract<GridInteractionHit, { kind: "fill-handle" | "table-resize" }>;

export function useGridBodyOverlayInteractions({
  gridRef,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  startFillDrag,
  startTableResizeDrag,
}: UseGridBodyOverlayInteractionsOptions): {
  bodyOverlayCursor: string | null;
  onBodyOverlayPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => boolean;
  onBodyOverlayPointerLeave: () => void;
  onBodyOverlayPointerMove: (event: ReactPointerEvent<HTMLDivElement>) => void;
} {
  const [bodyOverlayCursor, setBodyOverlayCursor] = useState<string | null>(null);

  const getHit = useCallback((clientX: number, clientY: number): OverlayHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    const point = getGridClientPoint(grid, clientX, clientY);
    const hit = hitTestGridInteraction({
      fillHandle: source.fillModel.editingCell ? false : {
        selection: source.fillModel.selection,
      },
      layout,
      point,
      renderTransaction,
      tableResize: source.tableModel.editingCell ? false : {
        activeCell: source.tableModel.activeCell,
        activeSheetId: source.tableModel.activeSheetId,
        preview: tableResizePreview,
        tables: source.tableModel.tables,
      },
    });
    return hit?.kind === "table-resize" || hit?.kind === "fill-handle" ? hit : null;
  }, [
    gridRef,
    layout,
    renderTransaction,
    source.fillModel,
    source.tableModel,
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
