import { useMemo, type RefObject } from "react";
import type { SpreadsheetTable } from "./spreadsheet-ui-session";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridFrameFillPreview,
  GridRuntimeInteractionSystemInput,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import {
  gridInteractionController,
} from "./spreadsheet-ui-renderer";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useGridInteractionControllers,
} from "./use-grid-interaction-controllers";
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

export interface GridHeaderResizeController {
  onColumnResizeAutoFit: (col: number) => void;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onRowResizeAutoFit: (row: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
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
  const header = useMemo(
    () => gridRuntime.createHeaderInteractionHandlers({
      autofitColumn: ({ col }) => {
        resizeController.onColumnResizeAutoFit(col);
      },
      autofitRow: ({ row }) => {
        resizeController.onRowResizeAutoFit(row);
      },
      extendColumnHeaderSelection: (col) => {
        const state = useSpreadsheetStore.getState();
        state.extendSelection({ row: rows - 1, col });
        state.focusGrid();
        gridRef.current?.focus();
      },
      extendRowHeaderSelection: (row) => {
        const state = useSpreadsheetStore.getState();
        state.extendSelection({ row, col: cols - 1 });
        state.focusGrid();
        gridRef.current?.focus();
      },
      openColumnContextMenu: ({ clientX, clientY, col }) => {
        if (!prepareColumnHeaderContextMenu(col, rows)) return;
        gridRef.current?.focus();

        onOpenContextMenu({ x: clientX, y: clientY, kind: "column" });
      },
      openRowContextMenu: ({ clientX, clientY, row }) => {
        if (!prepareRowHeaderContextMenu(row, cols)) return;
        gridRef.current?.focus();

        onOpenContextMenu({ x: clientX, y: clientY, kind: "row" });
      },
      resizeColumn: ({ col, startClientX, startWidth }) => {
        resizeController.onColumnResizeStart(col, startClientX, startWidth);
      },
      resizeRow: ({ row, startClientY, startHeight }) => {
        resizeController.onRowResizeStart(row, startClientY, startHeight);
      },
      selectAll: () => {
        if (!selectAllHeaders(rows, cols)) return;
        gridRef.current?.focus();
      },
      selectColumn: ({ additive, col, shift }) => {
        if (!selectColumnHeader(col, rows, shift, additive)) return false;
        gridRef.current?.focus();
        return true;
      },
      selectRow: ({ additive, row, shift }) => {
        if (!selectRowHeader(row, cols, shift, additive)) return false;
        gridRef.current?.focus();
        return true;
      },
    }),
    [
      cols,
      gridRef,
      gridRuntime,
      onOpenContextMenu,
      resizeController,
      rows,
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
    header,
    tableSelection,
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

function selectAllHeaders(rows: number, cols: number): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return false;

  if (state.editingCell) {
    state.commitEdit();
  }

  const nextState = useSpreadsheetStore.getState();
  nextState.setSelection(
    { row: 0, col: 0 },
    { row: rows - 1, col: cols - 1 },
  );
  nextState.focusGrid();
  return true;
}

function selectColumnHeader(
  col: number,
  rows: number,
  shift: boolean,
  additive: boolean,
): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return false;

  if (state.editingCell) {
    state.commitEdit();
  }

  const nextState = useSpreadsheetStore.getState();
  if (shift) {
    const anchorCol = nextState.selection.activeCell.col;
    nextState.setSelection(
      { row: 0, col: anchorCol },
      { row: rows - 1, col },
    );
  } else if (additive) {
    nextState.addSelectionRange(
      { row: 0, col },
      { row: rows - 1, col },
    );
  } else {
    nextState.setSelection(
      { row: 0, col },
      { row: rows - 1, col },
    );
  }

  nextState.focusGrid();
  return true;
}

function selectRowHeader(
  row: number,
  cols: number,
  shift: boolean,
  additive: boolean,
): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.isFormulaMode()) return false;

  if (state.editingCell) {
    state.commitEdit();
  }

  const nextState = useSpreadsheetStore.getState();
  if (shift) {
    const anchorRow = nextState.selection.activeCell.row;
    nextState.setSelection(
      { row: anchorRow, col: 0 },
      { row, col: cols - 1 },
    );
  } else if (additive) {
    nextState.addSelectionRange(
      { row, col: 0 },
      { row, col: cols - 1 },
    );
  } else {
    nextState.setSelection(
      { row, col: 0 },
      { row, col: cols - 1 },
    );
  }

  nextState.focusGrid();
  return true;
}

function prepareColumnHeaderContextMenu(col: number, rows: number): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.editingCell || state.isFormulaMode()) {
    return false;
  }

  if (!gridInteractionController.isSelectionWholeColumn(state.selection, col, rows)) {
    return selectColumnHeader(col, rows, false, false);
  }

  state.focusGrid();
  return true;
}

function prepareRowHeaderContextMenu(row: number, cols: number): boolean {
  const state = useSpreadsheetStore.getState();
  if (state.editingCell || state.isFormulaMode()) {
    return false;
  }

  if (!gridInteractionController.isSelectionWholeRow(state.selection, row, cols)) {
    return selectRowHeader(row, cols, false, false);
  }

  state.focusGrid();
  return true;
}
