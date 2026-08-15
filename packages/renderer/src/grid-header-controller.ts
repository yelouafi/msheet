import {
  createGridHeaderInteractionAdapter,
  type GridHeaderInteractionActions,
  type GridHeaderInteractionAdapter,
  type GridHeaderInteractionMouseEvent,
} from "./grid-header-interaction-adapter";
import {
  createGridHeaderSelectionDragAdapter,
  type GridHeaderSelectionDragWindowMouseEvent,
} from "./grid-header-selection-drag-adapter";
import type { GridSurfaceInteractionResolver } from "./grid-surface-interaction-resolver";
import type { GridHeaderSelectionDragIntent } from "./header-selection-drag";

export interface GridHeaderControllerInput {
  getActions: () => GridHeaderInteractionActions;
  getInteractionResolver: () => GridSurfaceInteractionResolver;
  onSelectionDragIntent: (intent: GridHeaderSelectionDragIntent) => void;
}

export interface GridHeaderController<
  TMouseEvent extends GridHeaderInteractionMouseEvent,
  TWindowMouseEvent extends GridHeaderSelectionDragWindowMouseEvent,
> extends GridHeaderInteractionAdapter<TMouseEvent> {
  clearSelectionDrag: () => void;
  onWindowBlur: () => void;
  onWindowMouseMove: (event: TWindowMouseEvent) => void;
  onWindowMouseUp: () => void;
}

export function createGridHeaderController<
  TMouseEvent extends GridHeaderInteractionMouseEvent,
  TWindowMouseEvent extends GridHeaderSelectionDragWindowMouseEvent =
    GridHeaderSelectionDragWindowMouseEvent,
>({
  getActions,
  getInteractionResolver,
  onSelectionDragIntent,
}: GridHeaderControllerInput): GridHeaderController<TMouseEvent, TWindowMouseEvent> {
  const selectionDrag = createGridHeaderSelectionDragAdapter({
    getInteractionResolver,
    onIntent: onSelectionDragIntent,
  });
  const interaction = createGridHeaderInteractionAdapter<TMouseEvent>({
    actions: {
      autofitColumn: (action) => {
        getActions().autofitColumn(action);
      },
      autofitRow: (action) => {
        getActions().autofitRow(action);
      },
      openColumnContextMenu: (action) => {
        getActions().openColumnContextMenu(action);
      },
      openRowContextMenu: (action) => {
        getActions().openRowContextMenu(action);
      },
      resizeColumn: (action) => {
        selectionDrag.clear();
        getActions().resizeColumn(action);
      },
      resizeRow: (action) => {
        selectionDrag.clear();
        getActions().resizeRow(action);
      },
      selectAll: () => {
        selectionDrag.clear();
        getActions().selectAll();
      },
      selectColumn: (action) => {
        const didSelect = getActions().selectColumn(action);
        if (didSelect !== false) {
          selectionDrag.start("column");
        }
        return didSelect;
      },
      selectRow: (action) => {
        const didSelect = getActions().selectRow(action);
        if (didSelect !== false) {
          selectionDrag.start("row");
        }
        return didSelect;
      },
      setCursor: (cursor) => {
        getActions().setCursor(cursor);
      },
    },
    getInteractionResolver,
  });

  return {
    ...interaction,
    clearSelectionDrag: selectionDrag.clear,
    onWindowBlur: selectionDrag.onWindowBlur,
    onWindowMouseMove: selectionDrag.onWindowMouseMove,
    onWindowMouseUp: selectionDrag.onWindowMouseUp,
  };
}
