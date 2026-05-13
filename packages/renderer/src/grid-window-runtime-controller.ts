import type {
  GridLayoutMetrics,
  LayoutOverscan,
} from "@msheet/grid-layout";
import type { GridViewportScrollSnapshot } from "./grid-client-point";
import {
  createGridRootScrollController,
  type GridRootScrollController,
} from "./grid-root-interaction-controller";
import {
  createGridRootScrollContentSize,
  createGridRootScrollModel,
  type GridRootScrollContentSize,
  type GridRootScrollModel,
} from "./grid-root-scroll-model";
import {
  createGridRootViewportController,
  type GridRootViewportController,
  type GridRootViewportStateUpdater,
} from "./grid-root-viewport-controller";
import {
  createGridRootVirtualScrollController,
  type GridRootVirtualScrollController,
} from "./grid-root-virtual-scroll-controller";
import type {
  GridViewportSizeSnapshot,
  GridViewportState,
} from "./grid-viewport-state";
import {
  createGridWindowModel,
  type GridWindowModel,
} from "./grid-window-model";
import type {
  FreezePaneMetrics,
  RenderSurfaceChrome,
} from "./transaction";

const EMPTY_FREEZE: Pick<
  FreezePaneMetrics,
  "frozenColumns" | "frozenRows" | "height" | "width"
> = {
  frozenColumns: 0,
  frozenRows: 0,
  height: 0,
  width: 0,
};

export interface GridWindowRuntimeControllerInput {
  chrome: RenderSurfaceChrome;
  freeze?: Pick<
    FreezePaneMetrics,
    "frozenColumns" | "frozenRows" | "height" | "width"
  >;
  getViewportState: () => GridViewportState;
  layout: GridLayoutMetrics;
  updateViewportState: GridRootViewportStateUpdater;
}

export interface GridWindowRuntimeModelInput {
  cols: number;
  fallbackSize?: GridViewportSizeSnapshot;
  overscan?: LayoutOverscan;
  rows: number;
  viewport: GridViewportState;
}

export interface GridWindowRuntimeController {
  createWindowModel: (input: GridWindowRuntimeModelInput) => GridWindowModel;
  getRootScrollModel: (
    viewportSize?: GridViewportSizeSnapshot,
  ) => GridRootScrollModel;
  rootViewportController: GridRootViewportController;
  scrollContentSize: GridRootScrollContentSize;
  scrollController: GridRootScrollController;
  virtualScrollController: GridRootVirtualScrollController;
}

export function createGridWindowRuntimeController({
  chrome,
  freeze = EMPTY_FREEZE,
  getViewportState,
  layout,
  updateViewportState,
}: GridWindowRuntimeControllerInput): GridWindowRuntimeController {
  const scrollContentSize = createGridRootScrollContentSize({
    chrome,
    freeze,
    layout,
  });
  const getRootScrollModel = (
    viewportSize: GridViewportSizeSnapshot = getViewportState(),
  ) =>
    createGridRootScrollModel({
      contentSize: scrollContentSize,
      viewportSize,
    });
  const getCurrentScroll = (): GridViewportScrollSnapshot => {
    const viewport = getViewportState();
    return {
      scrollLeft: viewport.scrollLeft,
      scrollTop: viewport.scrollTop,
    };
  };
  const rootViewportController = createGridRootViewportController({
    getScrollModel: getRootScrollModel,
    updateViewportState,
  });
  const virtualScrollController = createGridRootVirtualScrollController({
    chrome,
    freeze,
    getCurrentScroll,
    getScrollModel: getRootScrollModel,
  });
  const scrollController = createGridRootScrollController({
    onViewportScroll: rootViewportController.applyScroll,
  });

  return {
    createWindowModel: ({
      cols,
      fallbackSize,
      overscan,
      rows,
      viewport,
    }) => createGridWindowModel({
      chrome,
      cols,
      fallbackSize,
      freeze,
      layout,
      overscan,
      rows,
      viewport,
    }),
    getRootScrollModel,
    rootViewportController,
    scrollContentSize,
    scrollController,
    virtualScrollController,
  };
}
