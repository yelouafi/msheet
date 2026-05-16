import { useMemo, type RefObject } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import {
  gridInteractionController,
  type GridRuntimeBodyInteractionInput,
  type GridRuntimeCellPointerInteractionInput,
  type GridRuntimeHeaderInteractionInput,
  type GridRuntimeTableSelectionInteractionInput,
} from "./spreadsheet-ui-renderer";

interface UseGridRuntimeActionBridgeInput {
  cols: number;
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  resizeController: GridHeaderResizeController;
  rows: number;
}

export interface GridHeaderResizeController {
  onColumnResizeAutoFit: (col: number) => void;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onRowResizeAutoFit: (row: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
}

export interface GridPointerEditorSelectionRange {
  end: number;
  start: number;
}

export interface GridRuntimeActionBridge {
  body: GridRuntimeBodyInteractionInput;
  cellPointer: GridRuntimeCellPointerInteractionInput<
    Element | null,
    GridPointerEditorSelectionRange
  >;
  header: GridRuntimeHeaderInteractionInput;
  tableSelection: GridRuntimeTableSelectionInteractionInput;
}

export function useGridRuntimeActionBridge({
  cols,
  gridRef,
  onCloseContextMenu,
  onOpenContextMenu,
  resizeController,
  rows,
}: UseGridRuntimeActionBridgeInput): GridRuntimeActionBridge {
  const body = useMemo<GridRuntimeBodyInteractionInput>(
    () => ({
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
      onCloseContextMenu,
      onOpenContextMenu,
    ],
  );
  const cellPointer = useMemo<
    GridRuntimeCellPointerInteractionInput<
      Element | null,
      GridPointerEditorSelectionRange
    >
  >(
    () => ({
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
      onCloseContextMenu,
    ],
  );
  const header = useMemo<GridRuntimeHeaderInteractionInput>(
    () => ({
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
      onOpenContextMenu,
      resizeController,
      rows,
    ],
  );
  const tableSelection = useMemo<GridRuntimeTableSelectionInteractionInput>(
    () => ({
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
    [],
  );

  return useMemo(
    () => ({
      body,
      cellPointer,
      header,
      tableSelection,
    }),
    [
      body,
      cellPointer,
      header,
      tableSelection,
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
