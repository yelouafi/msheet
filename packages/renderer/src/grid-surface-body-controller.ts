import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type {
  GridBodyContextMenuKind,
  GridBodyContextMenuTarget,
} from "./grid-interaction-intents";
import {
  resolveGridSurfaceBodyContextMenuTarget,
} from "./grid-surface-interaction-intents";
import type { GridCellPointResolver } from "./grid-surface-interaction-resolver";

export interface GridSurfaceBodyMouseEvent {
  clientX: number;
  clientY: number;
  preventDefault: () => void;
}

export interface GridSurfaceBodyContextMenuAction {
  kind: GridBodyContextMenuKind;
  x: number;
  y: number;
}

export interface GridSurfaceBodyActions<TMouseEvent extends GridSurfaceBodyMouseEvent> {
  closeContextMenu: () => void;
  doubleClickCell: (coord: CellCoord) => void;
  focusGrid: () => void;
  openContextMenu: (action: GridSurfaceBodyContextMenuAction) => void;
  prepareContextMenu: (target: GridBodyContextMenuTarget) => boolean;
  shouldSuppressDoubleClick?: (event: TMouseEvent) => boolean;
}

export interface GridSurfaceBodyControllerInput<TMouseEvent extends GridSurfaceBodyMouseEvent> {
  actions: GridSurfaceBodyActions<TMouseEvent>;
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  rows: number;
  selection: SelectionState;
}

export interface GridSurfaceBodyController<TMouseEvent extends GridSurfaceBodyMouseEvent> {
  onContextMenu: (event: TMouseEvent) => void;
  onDoubleClick: (event: TMouseEvent) => void;
}

export function createGridSurfaceBodyController<TMouseEvent extends GridSurfaceBodyMouseEvent>({
  actions,
  cols,
  getCellFromPoint,
  rows,
  selection,
}: GridSurfaceBodyControllerInput<TMouseEvent>): GridSurfaceBodyController<TMouseEvent> {
  return {
    onContextMenu: (event) => {
      const target = resolveGridSurfaceBodyContextMenuTarget({
        clientX: event.clientX,
        clientY: event.clientY,
        cols,
        getCellFromPoint,
        rows,
        selection,
      });
      if (!target) return;
      if (!actions.prepareContextMenu(target)) return;

      event.preventDefault();
      actions.focusGrid();
      actions.openContextMenu({
        kind: target.kind,
        x: event.clientX,
        y: event.clientY,
      });
    },
    onDoubleClick: (event) => {
      actions.closeContextMenu();
      if (actions.shouldSuppressDoubleClick?.(event)) {
        event.preventDefault();
        return;
      }

      const coord = getCellFromPoint(event.clientX, event.clientY);
      if (!coord) return;

      actions.doubleClickCell(coord);
    },
  };
}
