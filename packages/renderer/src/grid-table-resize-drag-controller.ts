import type { RectBounds } from "@msheet/core/bounds";
import type { SpreadsheetTable } from "@msheet/core/types";
import type { GridLayoutMetrics } from "@msheet/grid-layout";
import {
  createTableResizeDragController,
  type TableResizeDragCommitIntent,
  type TableResizeDragModel,
  type TableResizePreview,
} from "./table-resize-overlay";
import {
  createGridDragLifecycleSession,
  type GridDragLifecycleSession,
} from "./grid-drag-lifecycle";
import type {
  GridSheetPointResolver,
} from "./grid-surface-interaction-resolver";
import type { SheetPoint } from "./transaction";

export interface GridTableResizeDragPointerEvent {
  clientX: number;
  clientY: number;
  pointerId: number;
}

export interface GridTableResizeDragKeyboardEvent {
  key: string;
}

export interface GridTableResizeDragActions {
  beginTableResizeDrag: () => void;
  commitTableResize: (tableId: string, bounds: RectBounds) => void;
  endTableResizeDrag: () => void;
  focusGrid: () => void;
  setTableResizePreview: (preview: TableResizePreview | null) => void;
}

export interface GridTableResizeDragControllerInput {
  getActions: () => GridTableResizeDragActions;
  getLayout: () => GridLayoutMetrics;
  getSheetPointFromPoint: () => GridSheetPointResolver;
}

export interface GridTableResizeDragController<
  TPointerEvent extends GridTableResizeDragPointerEvent,
  TKeyboardEvent extends GridTableResizeDragKeyboardEvent,
> {
  onWindowBlur: () => void;
  onWindowKeyDown: (event: TKeyboardEvent) => void;
  onWindowPointerCancel: (event: TPointerEvent) => void;
  onWindowPointerMove: (event: TPointerEvent) => void;
  onWindowPointerUp: (event: TPointerEvent) => void;
  startTableResizeDrag: (table: SpreadsheetTable, pointerId: number) => boolean;
}

type TableResizeDragSession = GridDragLifecycleSession<
  TableResizeDragModel,
  SheetPoint,
  TableResizePreview,
  TableResizeDragCommitIntent
>;

export function createGridTableResizeDragController<
  TPointerEvent extends GridTableResizeDragPointerEvent,
  TKeyboardEvent extends GridTableResizeDragKeyboardEvent,
>({
  getActions,
  getLayout,
  getSheetPointFromPoint,
}: GridTableResizeDragControllerInput): GridTableResizeDragController<
  TPointerEvent,
  TKeyboardEvent
> {
  const dragSession: TableResizeDragSession = createGridDragLifecycleSession();
  let activePointerId: number | null = null;

  const finishDrag = (commit: boolean, event?: TPointerEvent) => {
    if (activePointerId === null) return;
    if (event && event.pointerId !== activePointerId) return;

    const pointerId = activePointerId;
    const point = event
      ? getSheetPointFromPoint()(event.clientX, event.clientY)
      : null;
    const result = dragSession.stop({
      commit,
      target: point,
    });
    const actions = getActions();
    if (!result) {
      activePointerId = null;
      actions.setTableResizePreview(null);
      actions.endTableResizeDrag();
      return;
    }

    if (result.intent) {
      actions.commitTableResize(
        result.intent.preview.tableId,
        result.intent.preview.bounds,
      );
    }

    activePointerId = result.active ? pointerId : null;
    actions.setTableResizePreview(result.preview);
    if (activePointerId === null) {
      actions.endTableResizeDrag();
    }
  };

  return {
    onWindowBlur: () => {
      finishDrag(false);
    },
    onWindowKeyDown: (event) => {
      if (activePointerId === null || event.key !== "Escape") return;
      finishDrag(false);
    },
    onWindowPointerCancel: (event) => {
      finishDrag(false, event);
    },
    onWindowPointerMove: (event) => {
      if (event.pointerId !== activePointerId) return;

      const point = getSheetPointFromPoint()(event.clientX, event.clientY);
      const snapshot = dragSession.update(point);
      const actions = getActions();
      if (!snapshot) {
        activePointerId = null;
        actions.endTableResizeDrag();
        return;
      }

      actions.setTableResizePreview(snapshot.preview);
    },
    onWindowPointerUp: (event) => {
      finishDrag(true, event);
    },
    startTableResizeDrag: (table, pointerId) => {
      const controller = createTableResizeDragController({
        layout: getLayout(),
        table,
      });
      const actions = getActions();
      actions.focusGrid();
      actions.setTableResizePreview(dragSession.start(controller).preview);
      if (activePointerId === null) {
        actions.beginTableResizeDrag();
      }
      activePointerId = pointerId;
      return true;
    },
  };
}
