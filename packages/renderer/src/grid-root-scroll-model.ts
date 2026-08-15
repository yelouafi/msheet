import type { GridLayoutMetrics } from "@msheet/grid-layout";
import type { GridViewportScrollSnapshot } from "./grid-client-point";
import type { GridViewportSizeSnapshot } from "./grid-viewport-state";
import type {
  FreezePaneMetrics,
  RenderSurfaceChrome,
} from "./transaction";

export interface GridRootScrollContentSize {
  height: number;
  width: number;
}

export interface GridRootScrollContentSizeInput {
  chrome: RenderSurfaceChrome;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  layout: Pick<GridLayoutMetrics, "height" | "width">;
}

export interface GridRootScrollDelta {
  deltaLeft: number;
  deltaTop: number;
}

export interface GridRootScrollModel {
  contentHeight: number;
  contentWidth: number;
  maxScrollLeft: number;
  maxScrollTop: number;
  viewportHeight: number;
  viewportWidth: number;
}

export interface GridRootScrollModelInput {
  contentSize: GridRootScrollContentSize;
  viewportSize: GridViewportSizeSnapshot;
}

export function createGridRootScrollContentSize({
  chrome,
  freeze,
  layout,
}: GridRootScrollContentSizeInput): GridRootScrollContentSize {
  return {
    height: chrome.columnHeaderHeight + layout.height + freeze.height,
    width: chrome.rowHeaderWidth + layout.width + freeze.width,
  };
}

export function createGridRootScrollModel({
  contentSize,
  viewportSize,
}: GridRootScrollModelInput): GridRootScrollModel {
  const contentHeight = normalizeSize(contentSize.height);
  const contentWidth = normalizeSize(contentSize.width);
  const viewportHeight = normalizeSize(viewportSize.height);
  const viewportWidth = normalizeSize(viewportSize.width);

  return {
    contentHeight,
    contentWidth,
    maxScrollLeft: Math.max(0, contentWidth - viewportWidth),
    maxScrollTop: Math.max(0, contentHeight - viewportHeight),
    viewportHeight,
    viewportWidth,
  };
}

export function resolveGridRootScrollBy(
  model: GridRootScrollModel,
  current: GridViewportScrollSnapshot,
  delta: GridRootScrollDelta,
): GridViewportScrollSnapshot {
  return resolveGridRootScrollTo(model, {
    scrollLeft: current.scrollLeft + delta.deltaLeft,
    scrollTop: current.scrollTop + delta.deltaTop,
  });
}

export function resolveGridRootScrollTo(
  model: GridRootScrollModel,
  scroll: GridViewportScrollSnapshot,
): GridViewportScrollSnapshot {
  return {
    scrollLeft: clampScrollValue(scroll.scrollLeft, model.maxScrollLeft),
    scrollTop: clampScrollValue(scroll.scrollTop, model.maxScrollTop),
  };
}

function clampScrollValue(value: number, max: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.max(0, Math.min(value, max));
}

function normalizeSize(value: number): number {
  if (!Number.isFinite(value)) return 0;
  return Math.max(0, value);
}
