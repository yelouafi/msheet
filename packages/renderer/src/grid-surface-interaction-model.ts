import type { SelectionState } from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import type {
  GridRootInteractionControllers,
  GridRootInteractionSystem,
  GridRootWindowDragController,
} from "./grid-root-interaction-system";
import { createGridRootInteractionSystem } from "./grid-root-interaction-system";
import type {
  GridCellPointResolver,
  GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";

export interface GridSurfaceInteractionInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: (pointerId: number) => boolean;
  startTableResizeDrag: (table: GridReadTable, pointerId: number) => boolean;
}

export interface CreateGridSurfaceInteractionInputOptions {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: (pointerId: number) => boolean;
  startTableResizeDrag: (table: GridReadTable, pointerId: number) => boolean;
}

export function createGridSurfaceInteractionInput({
  cols,
  getCellFromPoint,
  interactionResolver,
  rows,
  selection,
  startFillDrag,
  startTableResizeDrag,
}: CreateGridSurfaceInteractionInputOptions): GridSurfaceInteractionInput {
  return {
    cols,
    getCellFromPoint,
    interactionResolver,
    rows,
    selection,
    startFillDrag,
    startTableResizeDrag,
  };
}

export interface CreateGridSurfaceRootInteractionSystemInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> {
  autofillDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  interactionControllers: GridRootInteractionControllers<
    TMouseEvent,
    TWindowMouseEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
  resizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  tableResizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
}

export function createGridSurfaceRootInteractionSystem<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
>({
  autofillDragController,
  interactionControllers,
  resizeDragController,
  tableResizeDragController,
}: CreateGridSurfaceRootInteractionSystemInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
>): GridRootInteractionSystem<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> {
  return createGridRootInteractionSystem({
    ...interactionControllers,
    autofillDragController,
    resizeDragController,
    tableResizeDragController,
  });
}
