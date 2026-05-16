import { useMemo, type RefObject } from "react";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridRuntimeInteractionSystemInput,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import {
  useGridInteractionControllers,
} from "./use-grid-interaction-controllers";
import {
  type GridRootSurfaceMouseEvent,
  type GridRootSurfacePointerEvent,
  type GridRootWindowDragController,
} from "./grid-root-interaction-types";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useTableResizeDrag } from "./use-table-resize-drag";
import type { SpreadsheetGridRuntime } from "./use-grid-runtime";
import {
  type GridHeaderResizeController,
  useGridRuntimeActionBridge,
} from "./use-grid-runtime-action-bridge";

interface UseGridSurfaceInteractionModelInput {
  dragModel: GridSurfaceDragModel;
  gridRef: RefObject<HTMLDivElement | null>;
  gridRuntime: SpreadsheetGridRuntime;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  rendererModelRevision: unknown;
  resizeController: GridHeaderResizeController;
  resizeDragController: GridRootWindowDragController;
}

interface UseGridSurfaceDragModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  gridRuntime: SpreadsheetGridRuntime;
  layout: GridLayoutMetrics;
  setTableResizePreview: (preview: TableResizePreview | null) => void;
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

export interface GridSurfaceDragModel {
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
  tableResizeDragController: ReturnType<typeof useTableResizeDrag>;
}

export function useGridSurfaceDragModel({
  gridRef,
  gridRuntime,
  layout,
  setTableResizePreview,
}: UseGridSurfaceDragModelInput): GridSurfaceDragModel {
  const tableResizeDragController = useTableResizeDrag({
    getSheetPointFromPoint: gridRuntime.getSheetPointFromPoint,
    gridRef,
    layout,
    setTableResizePreview,
  });

  return useMemo(
    () => ({
      startTableResizeDrag: tableResizeDragController.startTableResizeDrag,
      tableResizeDragController,
    }),
    [
      tableResizeDragController,
    ],
  );
}

export function useGridSurfaceInteractionModel({
  dragModel,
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
    () => gridRuntime.createBodyOverlayInteractionHandlers({
      startTableResizeDrag: dragModel.startTableResizeDrag,
    }),
    [
      dragModel.startTableResizeDrag,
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
        tableResizeDragController: dragModel.tableResizeDragController,
      },
    }),
    [
      dragModel.tableResizeDragController,
      gridRuntime,
      interactionControllers,
      resizeDragController,
    ],
  );
}
