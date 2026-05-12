import type { GridWindow } from "@msheet/grid-layout";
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
    viewport: resolvedViewport,
  });

  return {
    renderTransaction,
    viewport: resolvedViewport,
    visibleWindow: getPrimaryGridVisibleWindow(renderTransaction) ??
      createGridFallbackWindow({ cols, rows }),
  };
}

export function getPrimaryGridVisibleWindow(
  transaction: GridRenderTransaction,
): GridWindow | null {
  return transaction.cellPanes.find((pane) => pane.id === "body")?.window ?? null;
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
