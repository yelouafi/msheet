import type { CSSProperties } from "react";
import {
  createBorderEdgeKey,
  parseBorderEdgeKey,
  type BorderEdge,
  type BorderEdgeRef,
  type BorderStyle,
  type MergeRegion,
} from "./spreadsheet-ui-session";
import {
  getBorderEdgeLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import { coverGridSeamStrokeRect, rectToStyle, snapThinStrokeRect } from "./layout/sheet-layout";
import { getPaneAdjustedRect, type FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import {
  getVisibleBorderEdges,
  type BorderOverlayState,
} from "./border-overlay-visible-edges";

export interface BorderOverlayKeys {
  borderEdgesKey: string;
  filteredRowsKey: string;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  mergesKey: string;
}

export interface BorderOverlayLine {
  key: string;
  style: CSSProperties;
  stickyX: boolean;
  stickyY: boolean;
}

type BorderOverlayViewport = Pick<GridViewportState, "scrollLeft" | "scrollTop"> &
  Partial<Pick<GridViewportState, "width" | "height">>;

export function parseBorderOverlayState({
  borderEdgesKey,
  filteredRowsKey,
  hiddenColumnsKey,
  hiddenRowsKey,
  mergesKey,
}: BorderOverlayKeys): BorderOverlayState {
  return {
    borderEdges: JSON.parse(borderEdgesKey) as Record<string, BorderEdge>,
    hiddenColumns: JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
    hiddenRows: {
      ...(JSON.parse(hiddenRowsKey) as Record<number, boolean>),
      ...(JSON.parse(filteredRowsKey) as Record<number, boolean>),
    },
    merges: JSON.parse(mergesKey) as Record<string, MergeRegion>,
  };
}

function hasMatchingBorderStyle(
  candidate: BorderStyle | undefined,
  style: BorderStyle,
): candidate is BorderStyle {
  return (
    !!candidate
    && candidate.color === style.color
    && candidate.width === style.width
    && candidate.lineStyle === style.lineStyle
  );
}

function getBorderLineCss(
  style: BorderStyle,
  axis: "horizontal" | "vertical",
): CSSProperties {
  if (style.lineStyle === "solid") {
    return { backgroundColor: style.color };
  }

  return axis === "horizontal"
    ? {
        boxSizing: "border-box",
        borderTop: `${style.width}px ${style.lineStyle} ${style.color}`,
        backgroundColor: "transparent",
      }
    : {
        boxSizing: "border-box",
        borderLeft: `${style.width}px ${style.lineStyle} ${style.color}`,
        backgroundColor: "transparent",
      };
}

function getMaxConnectedHalfWidth(
  keys: string[],
  style: BorderStyle,
  borderEdges: Record<string, BorderStyle>,
): number {
  let maxHalfWidth = 0;

  for (const key of keys) {
    const candidate = borderEdges[key];
    if (!hasMatchingBorderStyle(candidate, style)) continue;
    maxHalfWidth = Math.max(maxHalfWidth, candidate.width / 2);
  }

  return maxHalfWidth;
}

function getJoinedBorderRect(
  rect: LayoutRect,
  edge: BorderEdgeRef,
  style: BorderStyle,
  borderEdges: Record<string, BorderStyle>,
  layout: GridLayoutMetrics,
): LayoutRect {
  const axis = edge.axis === "horizontal" ? "horizontal" : "vertical";
  const seamCoveredRect = snapThinStrokeRect(coverGridSeamStrokeRect(rect, axis), axis);

  if (edge.axis === "horizontal") {
    const leftBoundary = layout.columnBoundaries[edge.offset];
    const rightBoundary = layout.columnBoundaries[edge.offset + 1];
    const leftJoinHalfWidth = getMaxConnectedHalfWidth([
      createBorderEdgeKey("vertical", edge.offset, edge.line - 1),
      createBorderEdgeKey("vertical", edge.offset, edge.line),
    ], style, borderEdges);
    const rightJoinHalfWidth = getMaxConnectedHalfWidth([
      createBorderEdgeKey("vertical", edge.offset + 1, edge.line - 1),
      createBorderEdgeKey("vertical", edge.offset + 1, edge.line),
    ], style, borderEdges);
    const left = leftBoundary === undefined || leftJoinHalfWidth === 0
      ? seamCoveredRect.left
      : Math.min(seamCoveredRect.left, leftBoundary - leftJoinHalfWidth);
    const right = rightBoundary === undefined || rightJoinHalfWidth === 0
      ? seamCoveredRect.left + seamCoveredRect.width
      : Math.max(seamCoveredRect.left + seamCoveredRect.width, rightBoundary + rightJoinHalfWidth);

    return {
      ...seamCoveredRect,
      left,
      width: right - left,
    };
  }

  const topBoundary = layout.rowBoundaries[edge.offset];
  const bottomBoundary = layout.rowBoundaries[edge.offset + 1];
  const topJoinHalfWidth = getMaxConnectedHalfWidth([
    createBorderEdgeKey("horizontal", edge.offset, edge.line - 1),
    createBorderEdgeKey("horizontal", edge.offset, edge.line),
  ], style, borderEdges);
  const bottomJoinHalfWidth = getMaxConnectedHalfWidth([
    createBorderEdgeKey("horizontal", edge.offset + 1, edge.line - 1),
    createBorderEdgeKey("horizontal", edge.offset + 1, edge.line),
  ], style, borderEdges);
  const top = topBoundary === undefined || topJoinHalfWidth === 0
    ? seamCoveredRect.top
    : Math.min(seamCoveredRect.top, topBoundary - topJoinHalfWidth);
  const bottom = bottomBoundary === undefined || bottomJoinHalfWidth === 0
    ? seamCoveredRect.top + seamCoveredRect.height
    : Math.max(seamCoveredRect.top + seamCoveredRect.height, bottomBoundary + bottomJoinHalfWidth);

  return {
    ...seamCoveredRect,
    top,
    height: bottom - top,
  };
}

export function getBorderOverlayLines(
  state: BorderOverlayState,
  layout: GridLayoutMetrics,
  viewport: BorderOverlayViewport = { scrollLeft: 0, scrollTop: 0 },
  freeze: Pick<FreezePaneMetrics, "height" | "width"> = { height: 0, width: 0 },
): BorderOverlayLine[] {
  const visibleBorderEdges = getVisibleBorderEdges(state, layout);
  const visibleBorderStyles = Object.fromEntries(
    Object.entries(visibleBorderEdges).map(([key, edge]) => [key, edge.style]),
  ) as Record<string, BorderStyle>;

  return Object.entries(visibleBorderEdges).flatMap(([key, edgeState]) => {
    const edge = parseBorderEdgeKey(key);
    if (!edge) return [];

    const style = edgeState.style;
    const rect = getBorderEdgeLayoutRect(layout, edge, style.width);
    if (!rect) return [];

    const joinedRect = getJoinedBorderRect(rect, edge, style, visibleBorderStyles, layout);

    const adjustedRect = getPaneAdjustedRect(joinedRect, viewport, freeze);
    const clipBounds = getBorderClipBounds(rect, viewport, freeze);
    const visibleRect = clipBounds ? clipRect(adjustedRect, clipBounds) : adjustedRect;
    if (!visibleRect) return [];
    const stickyX = isRectInFrozenAxis(rect.left, rect.width, freeze.width);
    const stickyY = isRectInFrozenAxis(rect.top, rect.height, freeze.height);

    return [{
      key,
      style: {
        ...rectToStyle(visibleRect),
        ...getBorderLineCss(style, edge.axis),
      },
      stickyX,
      stickyY,
    }];
  });
}

function getBorderClipBounds(
  rect: LayoutRect,
  viewport: BorderOverlayViewport,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
): LayoutRect | null {
  if (!viewport.width || !viewport.height) return null;

  const surfaceWidth = Math.max(0, viewport.width - ROW_HEADER_WIDTH);
  const surfaceHeight = Math.max(0, viewport.height - COL_HEADER_HEIGHT);
  const frozenX = isRectInFrozenAxis(rect.left, rect.width, freeze.width);
  const frozenY = isRectInFrozenAxis(rect.top, rect.height, freeze.height);
  const width = frozenX ? freeze.width : Math.max(0, surfaceWidth - freeze.width);
  const height = frozenY ? freeze.height : Math.max(0, surfaceHeight - freeze.height);
  if (width <= 0 || height <= 0) return null;

  return {
    left: frozenX ? viewport.scrollLeft : viewport.scrollLeft + freeze.width,
    top: frozenY ? viewport.scrollTop : viewport.scrollTop + freeze.height,
    width,
    height,
  };
}

function clipRect(rect: LayoutRect, clipBounds: LayoutRect): LayoutRect | null {
  const left = Math.max(rect.left, clipBounds.left);
  const top = Math.max(rect.top, clipBounds.top);
  const right = Math.min(rect.left + rect.width, clipBounds.left + clipBounds.width);
  const bottom = Math.min(rect.top + rect.height, clipBounds.top + clipBounds.height);

  if (right <= left || bottom <= top) return null;

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}

function isRectInFrozenAxis(start: number, size: number, frozenSize: number): boolean {
  if (frozenSize <= 0) return false;
  return start + (size / 2) < frozenSize;
}
