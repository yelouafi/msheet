import { memo, useMemo, type CSSProperties } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { BorderStyle, MergeRegion } from "../engine/core/types";
import {
  createBorderEdgeKey,
  isBorderEdgeInsideMergedRegion,
  parseBorderEdgeKey,
  type BorderEdgeRef,
} from "../engine/formatting";
import {
  getBorderEdgeLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "../engine/layout";
import { coverGridSeamStrokeRect, rectToStyle, snapThinStrokeRect } from "./layout/sheet-layout";

interface BorderOverlayProps {
  layout: GridLayoutMetrics;
}

function hasMatchingBorderStyle(
  candidate: BorderStyle | undefined,
  style: BorderStyle,
): candidate is BorderStyle {
  return (
    !!candidate &&
    candidate.color === style.color &&
    candidate.width === style.width &&
    candidate.lineStyle === style.lineStyle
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

export const BorderOverlay = memo(function BorderOverlay({ layout }: BorderOverlayProps) {
  const borderEdgesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.borderEdges ?? {}),
  );
  const mergesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.merges ?? {}),
  );

  const borderEdges = useMemo(
    () => JSON.parse(borderEdgesKey) as Record<string, BorderStyle>,
    [borderEdgesKey],
  );
  const merges = useMemo(
    () => JSON.parse(mergesKey) as Record<string, MergeRegion>,
    [mergesKey],
  );
  const visibleBorderEdges = useMemo(() => {
    const result: Record<string, BorderStyle> = {};

    for (const [key, style] of Object.entries(borderEdges)) {
      const edge = parseBorderEdgeKey(key);
      if (!edge || isBorderEdgeInsideMergedRegion(merges, edge)) continue;
      result[key] = style;
    }

    return result;
  }, [borderEdges, merges]);

  const lines = useMemo(() => {
    return Object.entries(visibleBorderEdges).flatMap(([key, style]) => {
      const edge = parseBorderEdgeKey(key);
      if (!edge) return [];
      const rect = getBorderEdgeLayoutRect(layout, edge, style.width);
      if (!rect) return [];
      const joinedRect = getJoinedBorderRect(rect, edge, style, visibleBorderEdges, layout);

      return [{
        key,
        style: {
          ...rectToStyle(joinedRect),
          ...getBorderLineCss(style, edge.axis),
        },
      }];
    });
  }, [layout, visibleBorderEdges]);

  return (
    <div
      data-testid="border-overlay"
      aria-hidden="true"
      className="pointer-events-none absolute inset-0 z-10 overflow-visible"
    >
      {lines.map((line) => (
        <div
          key={line.key}
          data-border-edge-key={line.key}
          className="absolute"
          style={line.style}
        />
      ))}
    </div>
  );
});
