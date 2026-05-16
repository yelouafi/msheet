import {
  useMemo,
  type RefObject,
} from "react";
import {
  createGridSurfaceController,
  type GridRuntimeBodyInteractionHandlers,
  type GridRuntimeBodyOverlayInteractionHandlers,
  type GridRuntimeTableSelectionInteractionHandlers,
  type GridSurfaceController as RendererGridSurfaceController,
  type GridSurfaceInteractionInput,
} from "./spreadsheet-ui-renderer";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import type {
  GridRootSurfaceMouseEvent,
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";

type GridSurfacePointerEvent = GridRootSurfacePointerEvent;
type GridSurfaceMouseEvent = GridRootSurfaceMouseEvent;
export type GridSurfaceController = RendererGridSurfaceController<
  GridSurfacePointerEvent,
  GridSurfaceMouseEvent,
  PointerEvent
>;

interface UseGridSurfaceControllerInput {
  body: GridRuntimeBodyInteractionHandlers<GridRootSurfaceMouseEvent>;
  bodyOverlay: GridRuntimeBodyOverlayInteractionHandlers<
    GridRootSurfacePointerEvent
  >;
  gridRef: RefObject<HTMLDivElement | null>;
  interaction: GridSurfaceInteractionInput;
  tableSelection: GridRuntimeTableSelectionInteractionHandlers<
    GridRootSurfacePointerEvent,
    GridRootSurfaceMouseEvent
  >;
  onCloseContextMenu: () => void;
}

export function useGridSurfaceController({
  body,
  bodyOverlay,
  gridRef,
  interaction,
  tableSelection,
  onCloseContextMenu,
}: UseGridSurfaceControllerInput): GridSurfaceController {
  const {
    getCellFromPoint,
  } = interaction;
  const cellPointer = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu,
  });

  return useMemo(
    () => createGridSurfaceController({
      body: {
        onContextMenu: body.onContextMenu,
        onDoubleClick: body.onDoubleClick,
      },
      bodyOverlay: {
        cursor: bodyOverlay.cursor,
        onPointerDown: bodyOverlay.onPointerDown,
        onPointerLeave: bodyOverlay.onPointerLeave,
        onPointerMove: bodyOverlay.onPointerMove,
      },
      cell: {
        onPointerDown: cellPointer.onPointerDown,
        onWindowBlur: cellPointer.onWindowBlur,
        onWindowPointerCancel: cellPointer.onWindowPointerCancel,
        onWindowPointerMove: cellPointer.onWindowPointerMove,
        onWindowPointerUp: cellPointer.onWindowPointerUp,
      },
      tableSelection: {
        cursor: tableSelection.cursor,
        onPointerDown: tableSelection.onPointerDown,
        onPointerLeave: tableSelection.onPointerLeave,
        onPointerMove: tableSelection.onPointerMove,
      },
    }),
    [
      bodyOverlay.cursor,
      bodyOverlay.onPointerDown,
      bodyOverlay.onPointerLeave,
      bodyOverlay.onPointerMove,
      cellPointer.onPointerDown,
      cellPointer.onWindowBlur,
      cellPointer.onWindowPointerCancel,
      cellPointer.onWindowPointerMove,
      cellPointer.onWindowPointerUp,
      body.onContextMenu,
      body.onDoubleClick,
      tableSelection.cursor,
      tableSelection.onPointerDown,
      tableSelection.onPointerLeave,
      tableSelection.onPointerMove,
    ],
  );
}
