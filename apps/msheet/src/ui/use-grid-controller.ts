import {
  useLayoutEffect,
  useMemo,
  useRef,
} from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import {
  getGridRootElementProps,
} from "./grid-dom-bridge";
import { useGridActiveCellStoreBridge } from "./use-grid-active-cell-store-bridge";
import { useGridDimensionsStoreBridge } from "./use-grid-dimensions-store-bridge";
import { useGridEditorStateStoreBridge } from "./use-grid-editor-state-store-bridge";
import { gridRendererSession } from "../store/grid-renderer-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useGridRuntime,
  useGridRuntimeRendererModel,
  useGridRuntimeSheetOverlayModel,
} from "./use-grid-runtime";
import type { GridContextMenuKind } from "./grid-context-menu-types";
import type {
  GridRuntimeEditorSelectionRange,
  GridRuntimeInteractionHostActions,
} from "./spreadsheet-ui-renderer";
import type {
  CellReadContext,
  CellReadModel,
  FilterHeaderMenuModel,
  GridContextMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

export function useGridController() {
  const {
    cols,
    rows,
  } = useGridDimensionsStoreBridge();
  const {
    editingCell,
  } = useGridEditorStateStoreBridge();
  const {
    activeCell,
  } = useGridActiveCellStoreBridge();
  const gridRef = useRef<HTMLDivElement>(null);
  const {
    attachCanvasElement,
    runtime: gridRuntime,
  } = useGridRuntime({
    gridRef,
  });
  const {
    closeContextMenu,
  } = gridRuntime;
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const rendererStoreState = useSpreadsheetStore();
  const activeSheetId = rendererStoreState.activeSheetId;
  const gridKeyboardClipboardHandlers = useGridKeyboardClipboardHandlers({
    gridRef,
    onCloseContextMenu: closeContextMenu,
  });
  const rendererRuntimeFallbackModel = useMemo(
    () => gridRuntime.updateFromSession<
      CellReadModel,
      CellReadContext,
      WorksheetFilterTarget,
      WorksheetFilterSort,
      FilterHeaderMenuModel,
      GridContextMenuKind,
      GridContextMenuModel
    >({
      cols,
      contextMenu: {
        session: gridRendererSession,
      },
      layout,
      paintCacheKey: fontVersion,
      rows,
      session: gridRendererSession,
    }),
    [
      cols,
      fontVersion,
      gridRef,
      gridRuntime,
      layout,
      rendererStoreState,
      rows,
    ],
  );
  const rendererRuntimeModel = useGridRuntimeRendererModel(
    gridRuntime,
    rendererRuntimeFallbackModel,
  );
  const gridWindow = rendererRuntimeModel.gridWindow;
  const { freeze } = gridWindow.renderTransaction;
  useLayoutEffect(() => {
    gridRuntime.syncWindowHostState({
      attached: true,
    });

    return () => {
      gridRuntime.syncWindowHostState({
        attached: false,
      });
    };
  }, [
    freeze.frozenColumns,
    freeze.frozenRows,
    freeze.height,
    freeze.width,
    gridRuntime,
    layout,
  ]);
  const sheetOverlayModel = useGridRuntimeSheetOverlayModel(
    gridRuntime,
    rendererRuntimeModel.sheetOverlayModel,
  );
  const rootProps = useMemo(
    () =>
      getGridRootElementProps({
        gridRef,
        host: rendererRuntimeModel.gridRootHostModel.root,
      }),
    [
      gridRef,
      rendererRuntimeModel.gridRootHostModel.root,
    ],
  );
  useLayoutEffect(() => {
    gridRuntime.syncActiveCellIntoView({
      activeCell,
    });
  }, [
    activeCell.col,
    activeCell.row,
    activeSheetId,
    gridRuntime,
    layout,
  ]);
  useLayoutEffect(() => {
    gridRuntime.flushScheduledRepaint();
  }, [
    gridRuntime,
    rendererRuntimeModel,
  ]);
  const interactionHostActions = useMemo<
    GridRuntimeInteractionHostActions<Element>
  >(
    () => ({
      focusEditor: () => {
        useSpreadsheetStore.getState().focusEditor();
      },
      focusGrid: () => {
        useSpreadsheetStore.getState().focusGrid();
      },
      getEditorRestoreTarget: () =>
        globalThis.document?.activeElement ?? null,
      restoreEditorFocus,
    }),
    [],
  );
  useLayoutEffect(() => {
    gridRuntime.syncInteractionHostActions(interactionHostActions);

    return () => {
      gridRuntime.syncInteractionHostActions(null);
    };
  }, [
    gridRuntime,
    interactionHostActions,
  ]);
  useLayoutEffect(() => {
    gridRuntime.syncHostState({
      isEditingCell: editingCell !== null,
      keyboardClipboardController: gridKeyboardClipboardHandlers,
    });
  }, [
    editingCell,
    gridKeyboardClipboardHandlers,
    gridRuntime,
  ]);

  return {
    interactionLayerProps: {
      contextMenu: rendererRuntimeModel.contextMenu,
      layout,
      gridWindow,
      host: rendererRuntimeModel.gridRootHostModel.interactionLayer,
      sheetOverlayModel,
      onCloseContextMenu: closeContextMenu,
    },
    rootProps,
    viewportCanvasProps: {
      attachCanvasElement,
      model: rendererRuntimeModel.viewportCanvasModel,
    },
  };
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
