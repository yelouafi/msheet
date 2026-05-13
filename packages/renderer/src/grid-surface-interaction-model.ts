import type { SelectionState, SpreadsheetTable } from "@msheet/core/types";
import type {
  GridRootInteractionControllers,
  GridRootInteractionSystem,
  GridRootWindowDragController,
} from "./grid-root-interaction-system";
import { createGridRootInteractionSystem } from "./grid-root-interaction-system";
import type { GridRendererInput } from "./grid-renderer-input";
import type {
  GridCellPointResolver,
  GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";

export interface GridSurfaceInteractionInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

export interface CreateGridSurfaceInteractionInputOptions<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rendererInput: Pick<GridRendererInput<TReadModel, TReadContext>, "overlays">;
  rows: number;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

export function createGridSurfaceInteractionInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cols,
  getCellFromPoint,
  interactionResolver,
  rendererInput,
  rows,
  startFillDrag,
  startTableResizeDrag,
}: CreateGridSurfaceInteractionInputOptions<
  TReadModel,
  TReadContext
>): GridSurfaceInteractionInput {
  return {
    cols,
    getCellFromPoint,
    interactionResolver,
    rows,
    selection: rendererInput.overlays.fill.selection,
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
    TKeyboardEvent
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
    TKeyboardEvent
  >;
  tableResizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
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
