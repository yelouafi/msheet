import {
  resolveGridSurfaceHeaderContextMenuIntent,
  resolveGridSurfaceHeaderCursor,
  resolveGridSurfaceHeaderDoubleClickIntent,
  resolveGridSurfaceHeaderMouseDownIntent,
} from "./grid-surface-interaction-intents";
import type { GridSurfaceInteractionResolver } from "./grid-surface-interaction-resolver";

export interface GridHeaderInteractionMouseEvent {
  button: number;
  clientX: number;
  clientY: number;
  ctrlKey: boolean;
  metaKey: boolean;
  shiftKey: boolean;
  preventDefault: () => void;
  stopPropagation: () => void;
}

export interface GridHeaderColumnContextMenuAction {
  clientX: number;
  clientY: number;
  col: number;
}

export interface GridHeaderRowContextMenuAction {
  clientX: number;
  clientY: number;
  row: number;
}

export interface GridHeaderColumnSelectionAction {
  additive: boolean;
  col: number;
  shift: boolean;
}

export interface GridHeaderRowSelectionAction {
  additive: boolean;
  row: number;
  shift: boolean;
}

export interface GridHeaderColumnResizeAction {
  col: number;
  startClientX: number;
  startWidth: number;
}

export interface GridHeaderRowResizeAction {
  row: number;
  startClientY: number;
  startHeight: number;
}

export interface GridHeaderInteractionActions {
  autofitColumn: (action: { col: number }) => void;
  autofitRow: (action: { row: number }) => void;
  openColumnContextMenu: (action: GridHeaderColumnContextMenuAction) => void;
  openRowContextMenu: (action: GridHeaderRowContextMenuAction) => void;
  resizeColumn: (action: GridHeaderColumnResizeAction) => void;
  resizeRow: (action: GridHeaderRowResizeAction) => void;
  selectAll: () => void;
  selectColumn: (action: GridHeaderColumnSelectionAction) => boolean | void;
  selectRow: (action: GridHeaderRowSelectionAction) => boolean | void;
  setCursor: (cursor: string | null) => void;
}

export interface GridHeaderInteractionAdapterInput {
  actions: GridHeaderInteractionActions;
  getInteractionResolver: () => GridSurfaceInteractionResolver;
}

export interface GridHeaderInteractionAdapter<TMouseEvent extends GridHeaderInteractionMouseEvent> {
  onContextMenu: (event: TMouseEvent) => void;
  onDoubleClick: (event: TMouseEvent) => void;
  onMouseDown: (event: TMouseEvent) => void;
  onMouseLeave: () => void;
  onMouseMove: (event: TMouseEvent) => void;
}

export function createGridHeaderInteractionAdapter<TMouseEvent extends GridHeaderInteractionMouseEvent>({
  actions,
  getInteractionResolver,
}: GridHeaderInteractionAdapterInput): GridHeaderInteractionAdapter<TMouseEvent> {
  return {
    onContextMenu: (event) => {
      const interactionResolver = getInteractionResolver();
      const intent = resolveGridSurfaceHeaderContextMenuIntent({
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver,
      });
      if (!intent) return;

      event.preventDefault();
      event.stopPropagation();

      if (intent.kind === "column") {
        actions.openColumnContextMenu({
          clientX: event.clientX,
          clientY: event.clientY,
          col: intent.col,
        });
        return;
      }

      actions.openRowContextMenu({
        clientX: event.clientX,
        clientY: event.clientY,
        row: intent.row,
      });
    },
    onDoubleClick: (event) => {
      const interactionResolver = getInteractionResolver();
      const intent = resolveGridSurfaceHeaderDoubleClickIntent({
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver,
      });
      if (!intent) return;

      event.preventDefault();
      event.stopPropagation();

      if (intent.kind === "autofit-column") {
        actions.autofitColumn({ col: intent.col });
        return;
      }

      actions.autofitRow({ row: intent.row });
    },
    onMouseDown: (event) => {
      if (event.button !== 0) return;

      const interactionResolver = getInteractionResolver();
      const intent = resolveGridSurfaceHeaderMouseDownIntent({
        additive: event.metaKey || event.ctrlKey,
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver,
        shift: event.shiftKey,
      });
      if (!intent) return;

      event.preventDefault();
      event.stopPropagation();

      switch (intent.kind) {
        case "select-all":
          actions.selectAll();
          return;
        case "resize-column":
          actions.resizeColumn({
            col: intent.col,
            startClientX: event.clientX,
            startWidth: intent.startWidth,
          });
          return;
        case "resize-row":
          actions.resizeRow({
            row: intent.row,
            startClientY: event.clientY,
            startHeight: intent.startHeight,
          });
          return;
        case "select-column":
          actions.selectColumn({
            additive: intent.additive,
            col: intent.col,
            shift: intent.shift,
          });
          return;
        case "select-row":
          actions.selectRow({
            additive: intent.additive,
            row: intent.row,
            shift: intent.shift,
          });
          return;
      }
    },
    onMouseLeave: () => {
      actions.setCursor(null);
    },
    onMouseMove: (event) => {
      const interactionResolver = getInteractionResolver();
      actions.setCursor(resolveGridSurfaceHeaderCursor({
        clientX: event.clientX,
        clientY: event.clientY,
        interactionResolver,
      }));
    },
  };
}
