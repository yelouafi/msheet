import {
  useMemo,
} from "react";
import { useDocumentFontVersion } from "./use-document-font-version";
import { gridRendererSession } from "../store/grid-renderer-session";
import {
  getGridRuntimeRootElementProps,
  useGridRuntime,
  useGridRuntimeRendererModel,
  useGridRuntimeSheetOverlayModel,
} from "./use-grid-runtime";
import type { GridContextMenuKind } from "./grid-context-menu-types";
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
    attachCanvasElement,
    attachRootElement,
    runtime: gridRuntime,
  } = useGridRuntime();
  const {
    closeContextMenu,
  } = gridRuntime;
  const fontVersion = useDocumentFontVersion();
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
      contextMenu: {
        session: gridRendererSession,
      },
      paintCacheKey: fontVersion,
      session: gridRendererSession,
    }),
    [
      fontVersion,
      gridRuntime,
    ],
  );
  const rendererRuntimeModel = useGridRuntimeRendererModel(
    gridRuntime,
    rendererRuntimeFallbackModel,
  );
  const layout = rendererRuntimeModel.frameModel.layout;
  const gridWindow = rendererRuntimeModel.gridWindow;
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
