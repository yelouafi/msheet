import { useMemo, type RefObject } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import {
  type GridRuntimeBodyInteractionInput,
  type GridRuntimeCellPointerInteractionInput,
  type GridRuntimeEditorSelectionRange,
  type GridRuntimeHeaderInteractionInput,
} from "./spreadsheet-ui-renderer";

interface UseGridRuntimeActionBridgeInput {
  gridRef: RefObject<HTMLDivElement | null>;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
  resizeController: GridHeaderResizeController;
}

export interface GridHeaderResizeController {
  onColumnResizeAutoFit: (col: number) => void;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onRowResizeAutoFit: (row: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
}

export interface GridRuntimeActionBridge {
  body: GridRuntimeBodyInteractionInput;
  cellPointer: GridRuntimeCellPointerInteractionInput<Element | null>;
  focusGrid: () => void;
  header: GridRuntimeHeaderInteractionInput;
}

export function useGridRuntimeActionBridge({
  gridRef,
  onCloseContextMenu,
  onOpenContextMenu,
  resizeController,
}: UseGridRuntimeActionBridgeInput): GridRuntimeActionBridge {
  const focusGrid = useMemo(
    () => () => {
      useSpreadsheetStore.getState().focusGrid();
    },
    [],
  );
  const body = useMemo<GridRuntimeBodyInteractionInput>(
    () => ({
      closeContextMenu: onCloseContextMenu,
      focusEditor: () => {
        useSpreadsheetStore.getState().focusEditor();
      },
      focusGrid,
      openContextMenu: onOpenContextMenu,
    }),
    [
      focusGrid,
      onCloseContextMenu,
      onOpenContextMenu,
    ],
  );
  const cellPointer = useMemo<
    GridRuntimeCellPointerInteractionInput<Element | null>
  >(
    () => ({
      closeContextMenu: onCloseContextMenu,
      focusGrid: () => {
        gridRef.current?.focus();
      },
      getEditorRestoreTarget: () => document.activeElement,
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
      focusGrid,
      openColumnContextMenu: ({ clientX, clientY }) => {
        onOpenContextMenu({ x: clientX, y: clientY, kind: "column" });
      },
      openRowContextMenu: ({ clientX, clientY }) => {
        onOpenContextMenu({ x: clientX, y: clientY, kind: "row" });
      },
      resizeColumn: ({ col, startClientX, startWidth }) => {
        resizeController.onColumnResizeStart(col, startClientX, startWidth);
      },
      resizeRow: ({ row, startClientY, startHeight }) => {
        resizeController.onRowResizeStart(row, startClientY, startHeight);
      },
    }),
    [
      focusGrid,
      onOpenContextMenu,
      resizeController,
    ],
  );
  return useMemo(
    () => ({
      body,
      cellPointer,
      focusGrid,
      header,
    }),
    [
      body,
      cellPointer,
      focusGrid,
      header,
    ],
  );
}

function restoreEditorFocus(
  target: Element | null,
  selectionRange: GridRuntimeEditorSelectionRange | null,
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
