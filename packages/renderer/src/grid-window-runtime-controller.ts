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
  GridRenderTransactionOptions,
  RenderSurfaceChrome,
} from "./transaction";
import { createGridSplitPaneViewModel } from "./split-pane-view-model";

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
  splitPane?: GridRenderTransactionOptions["splitPane"];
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
  splitPane,
  updateViewportState,
}: GridWindowRuntimeControllerInput): GridWindowRuntimeController {
  const scrollContentSize = createGridRootScrollContentSize({
    chrome,
    freeze,
    layout,
  });
  const getRootScrollModel = (
    viewportSize: GridViewportSizeSnapshot = getViewportState(),
  ) => {
    const splitViewportSize = getSplitPaneViewportSize({
      chrome,
      splitPane,
      viewportSize,
    });
    return createGridRootScrollModel({
      contentSize: splitViewportSize
        ? {
            height: scrollContentSize.height
              + Math.max(0, viewportSize.height - splitViewportSize.height),
            width: scrollContentSize.width
              + Math.max(0, viewportSize.width - splitViewportSize.width),
          }
        : scrollContentSize,
      viewportSize,
    });
  };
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
    }) => {
      const model = createGridWindowModel({
        chrome,
        cols,
        fallbackSize,
        freeze,
        layout,
        overscan,
        rows,
        splitPane,
        viewport,
      });
      return {
        ...model,
        scrollbarModel: virtualScrollController.getScrollbarModel({
          viewportSize: model.viewport,
        }),
      };
    },
    getRootScrollModel,
    rootViewportController,
    scrollContentSize,
    scrollController,
    virtualScrollController,
  };
}

function getSplitPaneViewportSize({
  chrome,
  splitPane,
  viewportSize,
}: {
  chrome: RenderSurfaceChrome;
  splitPane?: GridRenderTransactionOptions["splitPane"];
  viewportSize: GridViewportSizeSnapshot;
}): GridViewportSizeSnapshot | null {
  if (!splitPane?.preference) return null;
  const model = createGridSplitPaneViewModel({
    activePaneId: splitPane.activePaneId,
    preference: splitPane.preference,
    scrolls: splitPane.scrolls,
    sheetSurfaceRect: {
      height: Math.max(0, viewportSize.height - chrome.columnHeaderHeight),
      left: chrome.rowHeaderWidth,
      top: chrome.columnHeaderHeight,
      width: Math.max(0, viewportSize.width - chrome.rowHeaderWidth),
    },
  });
  if (!model.enabled) return null;
  const active = model.panes.find((pane) => pane.id === model.activePaneId)
    ?? model.panes[0];
  if (!active) return null;

  return {
    height: active.rect.height + chrome.columnHeaderHeight,
    width: active.rect.width + chrome.rowHeaderWidth,
  };
}
