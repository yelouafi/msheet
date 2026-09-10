import type { GridWindow } from "@msheet/grid-layout";
import {
  createGridRootScrollbarModel,
  type GridRootScrollbarModel,
} from "./grid-root-scrollbar-model";
import {
  createGridRootScrollContentSize,
  createGridRootScrollModel,
} from "./grid-root-scroll-model";
import {
  buildGridRenderTransaction,
  type GridRenderTransaction,
  type GridRenderTransactionOptions,
} from "./transaction";
import type {
  GridViewportSizeSnapshot,
  GridViewportState,
} from "./grid-viewport-state";

const EMPTY_VIEWPORT_FALLBACK_SIZE: GridViewportSizeSnapshot = {
  width: 0,
  height: 0,
};

export interface GridWindowViewportInput {
  fallbackSize?: GridViewportSizeSnapshot;
  viewport: GridViewportState;
}

export interface GridWindowModelInput
  extends Omit<GridRenderTransactionOptions, "viewport"> {
  cols: number;
  fallbackSize?: GridViewportSizeSnapshot;
  rows: number;
  viewport: GridViewportState;
}

export interface GridWindowModel {
  renderTransaction: GridRenderTransaction;
  scrollbarModel: GridRootScrollbarModel;
  viewport: GridViewportState;
  visibleWindow: GridWindow;
}

export interface GridFallbackWindowInput {
  cols: number;
  rows: number;
}

export function resolveGridWindowViewport({
  fallbackSize = EMPTY_VIEWPORT_FALLBACK_SIZE,
  viewport,
}: GridWindowViewportInput): GridViewportState {
  const width = viewport.width || fallbackSize.width;
  const height = viewport.height || fallbackSize.height;

  if (viewport.width === width && viewport.height === height) {
    return viewport;
  }

  return {
    ...viewport,
    width,
    height,
  };
}

export function createGridWindowModel({
  chrome,
  cols,
  fallbackSize,
  freeze,
  layout,
  overscan,
  rows,
  splitPane,
  viewport,
}: GridWindowModelInput): GridWindowModel {
  const resolvedViewport = resolveGridWindowViewport({
    fallbackSize,
    viewport,
  });
  const renderTransaction = buildGridRenderTransaction({
    chrome,
    freeze,
    layout,
    overscan,
    splitPane,
    viewport: resolvedViewport,
  });
  const split = renderTransaction.splitPane;
  const activePane = split?.enabled
    ? renderTransaction.cellPanes.find(pane => pane.splitPaneId === split.activePaneId)
    : undefined;
  const contentSize = createGridRootScrollContentSize({
    chrome, freeze: renderTransaction.freeze, layout,
  });
  // Tracks stay at the root edge, but their range follows the active pane.
  // Use the captured pane so frozen/suppressed splits and clamped offsets agree
  // with both painting and hit testing.
  if (activePane) {
    contentSize.width += Math.max(0, resolvedViewport.width - chrome.rowHeaderWidth - activePane.sheetViewport.width);
    contentSize.height += Math.max(0, resolvedViewport.height - chrome.columnHeaderHeight - activePane.sheetViewport.height);
  }
  const scrollbarModel = createGridRootScrollbarModel({
    model: createGridRootScrollModel({
      contentSize,
      viewportSize: resolvedViewport,
    }),
    scroll: activePane ? {scrollLeft: activePane.sheetViewport.left, scrollTop: activePane.sheetViewport.top} : resolvedViewport,
  });

  return {
    renderTransaction,
    scrollbarModel,
    viewport: resolvedViewport,
    visibleWindow: getPrimaryGridVisibleWindow(renderTransaction) ??
      createGridFallbackWindow({ cols, rows }),
  };
}

export function getPrimaryGridVisibleWindow(
  transaction: GridRenderTransaction,
): GridWindow | null {
  return transaction.cellPanes.find((pane) => (
    pane.id === "body"
    || pane.splitPaneId === transaction.splitPane?.activePaneId
  ))?.window ?? transaction.cellPanes[0]?.window ?? null;
}

export function createGridFallbackWindow({
  cols,
  rows,
}: GridFallbackWindowInput): GridWindow {
  return {
    rowStart: 0,
    rowEnd: Math.max(0, rows - 1),
    colStart: 0,
    colEnd: Math.max(0, cols - 1),
  };
}
