import { useMemo, type RefObject } from "react";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridFrameFillPreview,
  GridRuntimeInteractionSystemInput,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useGridInteractionControllers,
} from "./use-grid-interaction-controllers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import {
  type GridRootSurfaceMouseEvent,
  type GridRootSurfacePointerEvent,
  type GridRootWindowDragController,
} from "./grid-root-interaction-types";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useTableResizeDrag } from "./use-table-resize-drag";
import type { SpreadsheetGridRuntime } from "./use-grid-runtime";

interface UseGridSurfaceInteractionModelInput {
  cols: number;
  dragModel: GridSurfaceDragModel;
  gridRef: RefObject<HTMLDivElement | null>;
  gridRuntime: SpreadsheetGridRuntime;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  rendererModelRevision: unknown;
  resizeController: GridHeaderResizeController;
  resizeDragController: GridRootWindowDragController;
  rows: number;
}

interface UseGridSurfaceDragModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  gridRuntime: SpreadsheetGridRuntime;
  layout: GridLayoutMetrics;
  setFillPreview: (preview: GridFrameFillPreview | null) => void;
  setTableResizePreview: (preview: TableResizePreview | null) => void;
}

interface GridPointerEditorSelectionRange {
  end: number;
  start: number;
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
  autofillDragController: ReturnType<typeof useGridAutofillDrag>;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
  tableResizeDragController: ReturnType<typeof useTableResizeDrag>;
}

export function useGridSurfaceDragModel({
  gridRef,
  gridRuntime,
  layout,
  setFillPreview,
  setTableResizePreview,
}: UseGridSurfaceDragModelInput): GridSurfaceDragModel {
  const tableResizeDragController = useTableResizeDrag({
    getSheetPointFromPoint: gridRuntime.getSheetPointFromPoint,
    gridRef,
    layout,
    setTableResizePreview,
  });
  const autofillDragController = useGridAutofillDrag({
    gridRef,
    getCellFromPoint: gridRuntime.getCellFromPoint,
    setFillPreview,
  });

  return useMemo(
    () => ({
      autofillDragController,
      startFillDrag: autofillDragController.startFillDrag,
      startTableResizeDrag: tableResizeDragController.startTableResizeDrag,
      tableResizeDragController,
    }),
    [
      autofillDragController,
      tableResizeDragController,
    ],
  );
}

export function useGridSurfaceInteractionModel({
  cols,
  dragModel,
  gridRef,
  gridRuntime,
  onCloseContextMenu,
  onOpenContextMenu,
  rendererModelRevision,
  resizeController,
  resizeDragController,
  rows,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const surfaceInteractionModel = useMemo(
    () => gridRuntime.createSurfaceInteractionModel({
      cols,
      rows,
      startFillDrag: dragModel.startFillDrag,
      startTableResizeDrag: dragModel.startTableResizeDrag,
    }),
    [
      cols,
      dragModel.startFillDrag,
      dragModel.startTableResizeDrag,
      gridRuntime,
      rendererModelRevision,
      rows,
    ],
  );
  const bodyOverlay = useMemo(
    () => gridRuntime.createBodyOverlayInteractionHandlers({
      startFillDrag: dragModel.startFillDrag,
      startTableResizeDrag: dragModel.startTableResizeDrag,
    }),
    [
      dragModel.startFillDrag,
      dragModel.startTableResizeDrag,
      gridRuntime,
      rendererModelRevision,
    ],
  );
  const body = useMemo(
    () => gridRuntime.createBodyInteractionHandlers({
      closeContextMenu: onCloseContextMenu,
      doubleClickCell: (coord) => {
        useSpreadsheetStore.getState().doubleClickCell(coord);
      },
      focusGrid: () => {
        gridRef.current?.focus();
      },
      openContextMenu: onOpenContextMenu,
      prepareContextMenu: (target) => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell || state.isFormulaMode()) {
          return false;
        }

        if (!target.selected) {
          state.setActiveCell(target.coord);
        }

        state.focusGrid();
        return true;
      },
    }),
    [
      gridRef,
      gridRuntime,
      onCloseContextMenu,
      onOpenContextMenu,
    ],
  );
  const cellPointer = useMemo(
    () => gridRuntime.createCellPointerInteractionHandlers<
      Element | null,
      GridPointerEditorSelectionRange
    >({
      beginPointerDrag: (coord, shift, additive) => {
        const state = useSpreadsheetStore.getState();
        const editorSelectionRange = state.isFormulaMode()
          ? {
              end: state.editorSelectionEnd,
              start: state.editorSelectionStart,
            }
          : null;

        state.pointerDownOnCell(coord, shift, additive);

        return {
          editorSelectionRange,
          shouldRestoreEditorFocus:
            useSpreadsheetStore.getState().pointerMode === "formulaRef",
        };
      },
      closeContextMenu: onCloseContextMenu,
      focusGrid: () => {
        gridRef.current?.focus();
      },
      getEditorRestoreTarget: () => document.activeElement,
      pointerMoveToCell: (coord) => {
        useSpreadsheetStore.getState().pointerMoveToCell(coord);
      },
      pointerUp: () => {
        useSpreadsheetStore.getState().pointerUp();
      },
      restoreEditorFocus,
    }),
    [
      gridRef,
      gridRuntime,
      onCloseContextMenu,
    ],
  );
  const tableSelection = useMemo(
    () => gridRuntime.createTableSelectionInteractionHandlers({
      selectTableRange: (intent, additive) => {
        const state = useSpreadsheetStore.getState();
        if (state.editingCell) {
          state.commitEdit();
        }

        const nextState = useSpreadsheetStore.getState();
        if (additive) {
          nextState.addSelectionRange(
            intent.hit.bounds.topLeft,
            intent.hit.bounds.bottomRight,
          );
        } else {
          nextState.setSelection(
            intent.hit.bounds.topLeft,
            intent.hit.bounds.bottomRight,
          );
        }
        nextState.focusGrid();
      },
    }),
    [
      gridRuntime,
      rendererModelRevision,
    ],
  );
  const interactionControllers = useGridInteractionControllers({
    body,
    bodyOverlay,
    cellPointer,
    gridRef,
    surfaceInteraction: surfaceInteractionModel.surfaceInteraction,
    tableSelection,
    onOpenContextMenu,
    resizeController,
  });
  return useMemo(
    (): GridSurfaceInteractionModel => ({
      rootInteractionInput: {
        autofillDragController: dragModel.autofillDragController,
        interactionControllers,
        resizeDragController,
        tableResizeDragController: dragModel.tableResizeDragController,
      },
    }),
    [
      dragModel.autofillDragController,
      dragModel.tableResizeDragController,
      interactionControllers,
      resizeDragController,
    ],
  );
}

function restoreEditorFocus(
  target: Element | null,
  selectionRange: GridPointerEditorSelectionRange | null,
) {
  if (!(target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement)) {
    return;
  }

  requestAnimationFrame(() => {
    if (!target.isConnected) return;
    target.focus();

    if (selectionRange && typeof target.setSelectionRange === "function") {
      target.setSelectionRange(selectionRange.start, selectionRange.end);
    }
  });
}
