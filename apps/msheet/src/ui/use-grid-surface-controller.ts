import {
  useMemo,
  type RefObject,
} from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import {
  createGridSurfaceController,
  type GridRuntimeBodyOverlayInteractionHandlers,
  type GridRuntimeTableSelectionInteractionHandlers,
  type GridSurfaceController as RendererGridSurfaceController,
  type GridSurfaceInteractionInput,
} from "./spreadsheet-ui-renderer";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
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
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
}

export function useGridSurfaceController({
  bodyOverlay,
  gridRef,
  interaction,
  tableSelection,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridSurfaceControllerInput): GridSurfaceController {
  const {
    cols,
    getCellFromPoint,
    rows,
    selection,
  } = interaction;
  const cellPointer = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu,
  });
  const {
    onContextMenu,
    onDoubleClick,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    selection,
    shouldSuppressDoubleClick: tableSelection.isTableSelectionEvent,
    onCloseContextMenu,
    onOpenContextMenu,
  });

  return useMemo(
    () => createGridSurfaceController({
      body: {
        onContextMenu,
        onDoubleClick,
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
      onContextMenu,
      onDoubleClick,
      tableSelection.cursor,
      tableSelection.onPointerDown,
      tableSelection.onPointerLeave,
      tableSelection.onPointerMove,
    ],
  );
}
