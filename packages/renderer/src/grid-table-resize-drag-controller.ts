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

export interface GridTableResizeDragMouseEvent {
  clientX: number;
  clientY: number;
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
  TMouseEvent extends GridTableResizeDragMouseEvent,
  TKeyboardEvent extends GridTableResizeDragKeyboardEvent,
> {
  onWindowKeyDown: (event: TKeyboardEvent) => void;
  onWindowMouseMove: (event: TMouseEvent) => void;
  onWindowMouseUp: (event: TMouseEvent) => void;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

type TableResizeDragSession = GridDragLifecycleSession<
  TableResizeDragModel,
  SheetPoint,
  TableResizePreview,
  TableResizeDragCommitIntent
>;

export function createGridTableResizeDragController<
  TMouseEvent extends GridTableResizeDragMouseEvent,
  TKeyboardEvent extends GridTableResizeDragKeyboardEvent,
>({
  getActions,
  getLayout,
  getSheetPointFromPoint,
}: GridTableResizeDragControllerInput): GridTableResizeDragController<
  TMouseEvent,
  TKeyboardEvent
> {
  const dragSession: TableResizeDragSession = createGridDragLifecycleSession();
  let active = false;

  const finishDrag = (commit: boolean, event?: TMouseEvent) => {
    if (!active) return;

    const point = event
      ? getSheetPointFromPoint()(event.clientX, event.clientY)
      : null;
    const result = dragSession.stop({
      commit,
      target: point,
    });
    const actions = getActions();
    if (!result) {
      active = false;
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

    active = result.active;
    actions.setTableResizePreview(result.preview);
    if (!active) {
      actions.endTableResizeDrag();
    }
  };

  return {
    onWindowKeyDown: (event) => {
      if (!active || event.key !== "Escape") return;
      finishDrag(false);
    },
    onWindowMouseMove: (event) => {
      if (!active) return;

      const point = getSheetPointFromPoint()(event.clientX, event.clientY);
      const snapshot = dragSession.update(point);
      const actions = getActions();
      if (!snapshot) {
        active = false;
        actions.endTableResizeDrag();
        return;
      }

      actions.setTableResizePreview(snapshot.preview);
    },
    onWindowMouseUp: (event) => {
      finishDrag(true, event);
    },
    startTableResizeDrag: (table) => {
      const controller = createTableResizeDragController({
        layout: getLayout(),
        table,
      });
      const actions = getActions();
      actions.focusGrid();
      actions.setTableResizePreview(dragSession.start(controller).preview);
      if (!active) {
        actions.beginTableResizeDrag();
      }
      active = true;
      return true;
    },
  };
}
