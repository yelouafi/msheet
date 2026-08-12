import type {
  GridLayoutMetrics,
  LayoutOverscan,
} from "@msheet/grid-layout";
import type {
  GridRendererRuntimeContextMenuInput,
  GridRendererRuntimeInput,
} from "./grid-renderer-runtime";
import {
  createGridRendererInputFromSession,
  createGridRendererLayoutFromSession,
  createGridRendererLayoutKeyFromSession,
  createGridRendererWindowStateInputFromSession,
  getGridRendererGridSizeFromSession,
  type GridRendererSession,
  type GridRendererSessionWithCells,
} from "./grid-renderer-session";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";
import type { GridWindowModel } from "./grid-window-model";
import type { RenderSurfaceChrome } from "./transaction";
import { DEFAULT_GRID_RENDER_SURFACE_CHROME } from "./transaction";
import { resolveGridOutlineChrome } from "./outline-controls-view-model";
import type { GridPageViewMode } from "./page-layout-view-model";
import type { GridSplitPanePreference } from "./split-pane-view-model";

export interface GridRuntimeGridSize {
  cols: number;
  rows: number;
}

export interface GridRuntimeSessionFrameLayoutCache {
  key: string;
  layout: GridLayoutMetrics;
}

export interface GridRuntimeSessionFrameBinding<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  contextMenu?: Omit<
    GridRendererRuntimeContextMenuInput<
      TContextMenuKind,
      TContextMenuModel
    >,
    "state"
  >;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
}

export interface GridRuntimeSessionFrameInput {
  chrome?: RenderSurfaceChrome;
  cols?: number;
  layout?: GridLayoutMetrics;
  overscan?: LayoutOverscan;
  paintCacheKey?: unknown;
  pageViewMode?: GridPageViewMode;
  rows?: number;
  showFormulas?: boolean;
  showHeadings?: boolean;
  splitPane?: Partial<GridSplitPanePreference> | null;
  splitPaneSheetId?: string;
  zoom?: number;
}

export interface GridRuntimeSessionFrameWindowState {
  model: GridWindowModel;
}

export interface CreateGridRuntimeSessionRendererInputOptions<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  binding: GridRuntimeSessionFrameBinding<
    TReadModel,
    TReadContext,
    TContextMenuKind,
    TContextMenuModel
  >;
  frameInput: GridRuntimeSessionFrameInput;
  gridSize: GridRuntimeGridSize;
  layout: GridLayoutMetrics;
  onViewportChange: () => void;
  syncWindowState: (
    input: ReturnType<typeof createGridRendererWindowStateInputFromSession>,
  ) => GridRuntimeSessionFrameWindowState;
}

export function resolveGridRuntimeSessionGridSize(
  input: {
    cols?: number;
    rows?: number;
    session: GridRendererSession;
  },
): GridRuntimeGridSize {
  const gridSize = getGridRendererGridSizeFromSession(input.session);

  return {
    cols: input.cols ?? gridSize.cols,
    rows: input.rows ?? gridSize.rows,
  };
}

export function resolveGridRuntimeSessionLayout<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cache,
  layout,
  session,
  zoom = 1,
}: {
  cache: GridRuntimeSessionFrameLayoutCache | null;
  layout?: GridLayoutMetrics;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
  zoom?: number;
}): {
  cache: GridRuntimeSessionFrameLayoutCache | null;
  layout: GridLayoutMetrics;
} {
  if (layout) {
    return {
      cache: null,
      layout,
    };
  }

  const resolvedZoom = normalizeGridZoom(zoom);
  const key = createGridRendererLayoutKeyFromSession(session, resolvedZoom);
  if (cache?.key === key) {
    return {
      cache,
      layout: cache.layout,
    };
  }

  const nextLayout = createGridRendererLayoutFromSession(session, resolvedZoom);
  return {
    cache: {
      key,
      layout: nextLayout,
    },
    layout: nextLayout,
  };
}

export function createGridRuntimeSessionRendererInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
>({
  binding,
  frameInput,
  gridSize,
  layout,
  onViewportChange,
  syncWindowState,
}: CreateGridRuntimeSessionRendererInputOptions<
  TReadModel,
  TReadContext,
  TContextMenuKind,
  TContextMenuModel
>): GridRendererRuntimeInput<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort,
  TFilterMenu,
  TContextMenuKind,
  TContextMenuModel
> {
  const zoom = normalizeGridZoom(frameInput.zoom);
  const baseChrome = frameInput.chrome ?? {
    columnHeaderHeight: DEFAULT_GRID_RENDER_SURFACE_CHROME.columnHeaderHeight * zoom,
    rowHeaderWidth: DEFAULT_GRID_RENDER_SURFACE_CHROME.rowHeaderWidth * zoom,
  };
  const sessionState = binding.session.getState();
  const activeSheet = binding.session.grid.getDocumentState().sheets[
    sessionState.activeSheetId
  ];
  const resolvedChrome = resolveGridOutlineChrome(
    baseChrome,
    activeSheet?.rowGroups ?? [],
    activeSheet?.columnGroups ?? [],
  );
  const chrome = frameInput.showHeadings === false
    ? {
      ...resolvedChrome,
      columnHeaderHeight: 0,
      columnOutlineGutterHeight: 0,
      rowHeaderWidth: 0,
      rowOutlineGutterWidth: 0,
    }
    : resolvedChrome;
  const windowState = syncWindowState(
    createGridRendererWindowStateInputFromSession(binding.session, {
      chrome,
      cols: gridSize.cols,
      layout,
      onViewportChange,
      overscan: frameInput.overscan,
      rows: gridSize.rows,
      splitPane: frameInput.splitPane
        ? { preference: frameInput.splitPane }
        : null,
      splitPaneSheetId: frameInput.splitPaneSheetId,
    }),
  );

  return {
    contextMenu: binding.contextMenu,
    input: createGridRendererInputFromSession<
      TReadModel,
      TReadContext,
      TFilterTarget,
      TSort,
      TFilterMenu
    >(binding.session, {
      gridWindow: windowState.model,
      layout,
      pageViewMode: frameInput.pageViewMode,
      showFormulas: frameInput.showFormulas,
      zoom,
    }),
    paintCacheKey: frameInput.paintCacheKey,
  };
}

function normalizeGridZoom(value: number | undefined): number {
  if (!Number.isFinite(value)) return 1;
  return Math.min(2, Math.max(0.5, value ?? 1));
}
