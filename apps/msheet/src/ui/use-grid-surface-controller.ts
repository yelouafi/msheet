import {
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  createGridSurfaceController,
  type GridCellPointResolver,
  type GridSurfaceController as RendererGridSurfaceController,
  type GridSurfaceInteractionResolver,
} from "./spreadsheet-ui-renderer";
import type {
  SelectionState,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridBodyOverlayInteractions } from "./use-grid-body-overlay-interactions";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridTableSelection } from "./use-grid-table-selection";

type GridSurfacePointerEvent = ReactPointerEvent<HTMLDivElement>;
type GridSurfaceMouseEvent = ReactMouseEvent<HTMLDivElement>;
export type GridSurfaceController = RendererGridSurfaceController<
  GridSurfacePointerEvent,
  GridSurfaceMouseEvent,
  PointerEvent
>;

export interface GridSurfaceInteractionInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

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
        cursor: bodyOverlay.bodyOverlayCursor,
        onPointerDown: bodyOverlay.onBodyOverlayPointerDown,
        onPointerLeave: bodyOverlay.onBodyOverlayPointerLeave,
        onPointerMove: bodyOverlay.onBodyOverlayPointerMove,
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
      bodyOverlay.bodyOverlayCursor,
      bodyOverlay.onBodyOverlayPointerDown,
      bodyOverlay.onBodyOverlayPointerLeave,
      bodyOverlay.onBodyOverlayPointerMove,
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
