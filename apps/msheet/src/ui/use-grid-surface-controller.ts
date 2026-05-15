import {
  useMemo,
  type RefObject,
} from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import {
  createGridSurfaceController,
  type GridRuntimeBodyOverlayInteractionHandlers,
  type GridSurfaceController as RendererGridSurfaceController,
  type GridSurfaceInteractionInput,
} from "./spreadsheet-ui-renderer";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridTableSelection } from "./use-grid-table-selection";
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
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
}

export function useGridSurfaceController({
  bodyOverlay,
  gridRef,
  interaction,
  onCloseContextMenu,
  onOpenContextMenu,
}: UseGridSurfaceControllerInput): GridSurfaceController {
  const {
    cols,
    getCellFromPoint,
    interactionResolver,
    rows,
    selection,
  } = interaction;
  const tableSelection = useGridTableSelection({
    interactionResolver,
    selection,
  });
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
        cursor: tableSelection.tableSelectionCursor,
        onPointerDown: tableSelection.onTableSelectionPointerDown,
        onPointerLeave: tableSelection.onTableSelectionPointerLeave,
        onPointerMove: tableSelection.onTableSelectionPointerMove,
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
      tableSelection.onTableSelectionPointerDown,
      tableSelection.onTableSelectionPointerLeave,
      tableSelection.onTableSelectionPointerMove,
      tableSelection.tableSelectionCursor,
    ],
  );
}
