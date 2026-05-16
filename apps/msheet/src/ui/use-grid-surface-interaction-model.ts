import { useMemo, type RefObject } from "react";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridRuntimeInteractionSystemInput,
} from "./spreadsheet-ui-renderer";
import {
  useGridInteractionControllers,
} from "./use-grid-interaction-controllers";
import {
  type GridRootSurfaceMouseEvent,
  type GridRootSurfacePointerEvent,
  type GridRootWindowDragController,
} from "./grid-root-interaction-types";
import type { SpreadsheetGridRuntime } from "./use-grid-runtime";
import {
  type GridHeaderResizeController,
  useGridRuntimeActionBridge,
} from "./use-grid-runtime-action-bridge";

interface UseGridSurfaceInteractionModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  gridRuntime: SpreadsheetGridRuntime;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  rendererModelRevision: unknown;
  resizeController: GridHeaderResizeController;
  resizeDragController: GridRootWindowDragController;
}

export type GridSurfaceInteractionSystemInput = GridRuntimeInteractionSystemInput<
  MouseEvent,
  MouseEvent,
  KeyboardEvent,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  PointerEvent
>;

export interface GridSurfaceInteractionModel {
  rootInteractionInput: GridSurfaceInteractionSystemInput;
}

export function useGridSurfaceInteractionModel({
  gridRef,
  gridRuntime,
  onCloseContextMenu,
  onOpenContextMenu,
  rendererModelRevision,
  resizeController,
  resizeDragController,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const actions = useGridRuntimeActionBridge({
    gridRef,
    onCloseContextMenu,
    onOpenContextMenu,
    resizeController,
  });
  const bodyOverlay = useMemo(
    () => gridRuntime.createBodyOverlayInteractionHandlers(),
    [
      gridRuntime,
      rendererModelRevision,
    ],
  );
  const body = useMemo(
    () => gridRuntime.createBodyInteractionHandlers(actions.body),
    [
      actions.body,
      gridRuntime,
    ],
  );
  const cellPointer = useMemo(
    () => gridRuntime.createCellPointerInteractionHandlers(actions.cellPointer),
    [
      actions.cellPointer,
      gridRuntime,
    ],
  );
  const header = useMemo(
    () => gridRuntime.createHeaderInteractionHandlers(actions.header),
    [
      actions.header,
      gridRuntime,
    ],
  );
  const tableSelection = useMemo(
    () => gridRuntime.createTableSelectionInteractionHandlers({
      focusGrid: actions.focusGrid,
    }),
    [
      actions.focusGrid,
      gridRuntime,
      rendererModelRevision,
    ],
  );
  const interactionControllers = useGridInteractionControllers({
    body,
    bodyOverlay,
    cellPointer,
    header,
    tableSelection,
  });
  return useMemo(
    (): GridSurfaceInteractionModel => ({
      rootInteractionInput: {
        autofillDragController: gridRuntime.getAutofillDragController(),
        interactionControllers,
        resizeDragController,
        tableResizeDragController: gridRuntime.getTableResizeDragController(),
      },
    }),
    [
      gridRuntime,
      interactionControllers,
      resizeDragController,
    ],
  );
}
