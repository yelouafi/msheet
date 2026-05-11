import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  createGridSurfaceInteractionAdapter,
  type GridSurfaceInteractionAdapter,
} from "./grid-surface-interaction-adapter";
import type { GridSurfaceInteractionInput } from "./grid-surface-interaction-input";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridBodyOverlayInteractions } from "./use-grid-body-overlay-interactions";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridTableSelection } from "./use-grid-table-selection";

type GridSurfacePointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridSurfaceMouseEvent = ReactMouseEvent<HTMLDivElement>;
export type GridSurfaceController = GridSurfaceInteractionAdapter<
  GridSurfacePointerEvent,
  GridSurfaceMouseEvent
>;

interface UseGridSurfaceControllerInput {
  gridRef: RefObject<HTMLDivElement | null>;
  interaction: GridSurfaceInteractionInput;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
}

export function useGridSurfaceController({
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
    startFillDrag,
    startTableResizeDrag,
  } = interaction;
  const bodyOverlay = useGridBodyOverlayInteractions({
    interactionResolver,
    startFillDrag,
    startTableResizeDrag,
  });
  const tableSelection = useGridTableSelection({
    interactionResolver,
    selection,
  });
  const {
    onPointerDown: onCellPointerDown,
  } = useGridPointerDrag({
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
    () => createGridSurfaceInteractionAdapter({
      body: {
        onContextMenu,
        onDoubleClick,
      },
      bodyOverlay: {
        cursor: bodyOverlay.bodyOverlayCursor,
        onPointerDown: bodyOverlay.onBodyOverlayPointerDown,
        onPointerLeave: bodyOverlay.onBodyOverlayPointerLeave,
        onPointerMove: bodyOverlay.onBodyOverlayPointerMove,
      },
      cell: {
        onPointerDown: onCellPointerDown,
      },
      interaction,
      tableSelection: {
        cursor: tableSelection.tableSelectionCursor,
        onPointerDown: tableSelection.onTableSelectionPointerDown,
        onPointerLeave: tableSelection.onTableSelectionPointerLeave,
        onPointerMove: tableSelection.onTableSelectionPointerMove,
      },
    }),
    [
      bodyOverlay.bodyOverlayCursor,
      bodyOverlay.onBodyOverlayPointerDown,
      bodyOverlay.onBodyOverlayPointerLeave,
      bodyOverlay.onBodyOverlayPointerMove,
      interaction,
      onCellPointerDown,
      onContextMenu,
      onDoubleClick,
      tableSelection.onTableSelectionPointerDown,
      tableSelection.onTableSelectionPointerLeave,
      tableSelection.onTableSelectionPointerMove,
      tableSelection.tableSelectionCursor,
    ],
  );
}
