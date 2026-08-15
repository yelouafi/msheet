import { useLayoutEffect, useMemo } from "react";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { getGridRendererRuntimeBinding } from "../store/grid-renderer-runtime-binding";
import {
  getGridRuntimeRootElementProps,
  useGridRuntime,
  useGridRuntimeRendererModel,
  useGridRuntimeSheetOverlayModel,
} from "./use-grid-runtime";
import type { GridContextMenuKind } from "./grid-context-menu-types";
import type {
  FilterHeaderMenuModel,
  GridContextMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";
import type {
  GridPageViewMode,
  GridSplitPanePreference,
} from "./spreadsheet-ui-renderer";

export function useGridController(
  zoom: number = 1,
  viewportRevision: number = 0,
  showHeadings: boolean = true,
  showFormulas: boolean = false,
  pageViewMode: GridPageViewMode = "normal",
  splitPane?: GridSplitPanePreference,
  splitPaneSheetId?: string,
) {
  const runtimeId = useSpreadsheetStore((state) => state.runtimeId);
  const gridRendererRuntime = useMemo(
    () => getGridRendererRuntimeBinding(),
    [runtimeId],
  );
  const {
    attachCanvasElement,
    attachRootElement,
    runtime: gridRuntime,
  } = useGridRuntime(runtimeId);
  const {
    closeContextMenu,
  } = gridRuntime;
  const fontVersion = useDocumentFontVersion();
  const rendererRuntimeFallbackModel = useMemo(
    () => {
      gridRuntime.bindSessionRuntime({
        contextMenu: {
          session: gridRendererRuntime.session,
        },
        interaction: gridRendererRuntime.interaction,
        invalidation: gridRendererRuntime.invalidation,
        session: gridRendererRuntime.session,
      });

      return gridRuntime.updateSessionFrame<
        WorksheetFilterTarget,
        WorksheetFilterSort,
        FilterHeaderMenuModel,
        GridContextMenuKind,
        GridContextMenuModel
      >({
        paintCacheKey: `${fontVersion}:${zoom}:${showHeadings ? "headings" : "no-headings"}:${showFormulas ? "formulas" : "values"}:${pageViewMode}`,
        pageViewMode,
        showFormulas,
        showHeadings,
        splitPane,
        splitPaneSheetId,
        zoom,
      });
    },
    [
      fontVersion,
      gridRendererRuntime,
      gridRuntime,
      pageViewMode,
      showFormulas,
      showHeadings,
      splitPane,
      splitPaneSheetId,
      zoom,
    ],
  );
  const rendererRuntimeModel = useGridRuntimeRendererModel(
    gridRuntime,
    rendererRuntimeFallbackModel,
  );
  useLayoutEffect(() => {
    gridRuntime.refreshViewportSize();
  }, [gridRuntime, viewportRevision]);
  const sheetOverlayModel = useGridRuntimeSheetOverlayModel(
    gridRuntime,
    rendererRuntimeModel.sheetOverlayModel,
  );
  const rootProps = useMemo(
    () =>
      getGridRuntimeRootElementProps({
        attachRootElement,
        host: rendererRuntimeModel.gridRootHostModel.root,
      }),
    [
      attachRootElement,
      rendererRuntimeModel.gridRootHostModel.root,
    ],
  );
  return {
    interactionLayerProps: {
      contextMenu: rendererRuntimeModel.contextMenu,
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
