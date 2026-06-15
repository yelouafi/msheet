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
  rows?: number;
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
}: {
  cache: GridRuntimeSessionFrameLayoutCache | null;
  layout?: GridLayoutMetrics;
  session: GridRendererSessionWithCells<TReadModel, TReadContext>;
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

  const key = createGridRendererLayoutKeyFromSession(session);
  if (cache?.key === key) {
    return {
      cache,
      layout: cache.layout,
    };
  }

  const nextLayout = createGridRendererLayoutFromSession(session);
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
  const windowState = syncWindowState(
    createGridRendererWindowStateInputFromSession(binding.session, {
      chrome: frameInput.chrome,
      cols: gridSize.cols,
      layout,
      onViewportChange,
      overscan: frameInput.overscan,
      rows: gridSize.rows,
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
    }),
    paintCacheKey: frameInput.paintCacheKey,
  };
}
