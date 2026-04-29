import { memo, useMemo, type CSSProperties } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { BorderEdge, BorderStyle, CellCoord, MergeRegion } from "@msheet/engine/core/types";
import {
  createBorderEdgeKey,
  getOwnerCellForBorderEdge,
  isBorderEdgeInsideMergedRegion,
  normalizeBorderEdge,
  parseBorderEdgeKey,
  type BorderEdgeOwner,
  type BorderEdgeRef,
} from "@msheet/engine/formatting";
import {
  getBorderEdgeLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/engine/layout";
import { coverGridSeamStrokeRect, rectToStyle, snapThinStrokeRect } from "./layout/sheet-layout";

interface BorderOverlayProps {
  layout: GridLayoutMetrics;
}

interface ResolvedVisibleBorderEdge {
  style: BorderStyle;
  order: number;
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

function isCellHidden(
  coord: CellCoord,
  hiddenRows: Record<number, boolean>,
  hiddenColumns: Record<number, boolean>,
): boolean {
  return !!hiddenRows[coord.row] || !!hiddenColumns[coord.col];
}

function findNextVisibleBoundary(
  index: number,
  hidden: Record<number, boolean>,
  count: number,
): number {
  let next = index + 1;
  while (next < count && hidden[next]) {
    next += 1;
  }
  return Math.min(next, count);
}

function getProjectedVisibleEdge(
  edge: BorderEdgeRef,
  owner: BorderEdgeOwner,
  ownerCell: CellCoord,
  rowCount: number,
  colCount: number,
  hiddenRows: Record<number, boolean>,
  hiddenColumns: Record<number, boolean>,
): BorderEdgeRef {
  if (edge.axis === "horizontal") {
    return owner === "start"
      ? {
          axis: "horizontal",
          line: findNextVisibleBoundary(ownerCell.row, hiddenRows, rowCount),
          offset: ownerCell.col,
        }
      : {
          axis: "horizontal",
          line: ownerCell.row,
          offset: ownerCell.col,
        };
  }

  return owner === "start"
    ? {
        axis: "vertical",
        line: findNextVisibleBoundary(ownerCell.col, hiddenColumns, colCount),
        offset: ownerCell.row,
      }
    : {
        axis: "vertical",
        line: ownerCell.col,
        offset: ownerCell.row,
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
  const hiddenColumnsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenColumns ?? {}),
  );
  const hiddenRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenRows ?? {}),
  );
  const filteredRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.filteredRows ?? {}),
  );

  const borderEdges = useMemo(
    () => JSON.parse(borderEdgesKey) as Record<string, BorderEdge>,
    [borderEdgesKey],
  );
  const merges = useMemo(
    () => JSON.parse(mergesKey) as Record<string, MergeRegion>,
    [mergesKey],
  );
  const hiddenColumns = useMemo(
    () => JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
    [hiddenColumnsKey],
  );
  const hiddenRows = useMemo(
    () => ({
      ...(JSON.parse(hiddenRowsKey) as Record<number, boolean>),
      ...(JSON.parse(filteredRowsKey) as Record<number, boolean>),
    }),
    [filteredRowsKey, hiddenRowsKey],
  );
  const visibleBorderEdges = useMemo(() => {
    const result: Record<string, ResolvedVisibleBorderEdge> = {};
    const rowCount = Math.max(0, layout.rowBoundaries.length - 1);
    const colCount = Math.max(0, layout.columnBoundaries.length - 1);

    for (const [key, edgeState] of Object.entries(borderEdges)) {
      const edge = parseBorderEdgeKey(key);
      if (!edge || isBorderEdgeInsideMergedRegion(merges, edge)) continue;

      const normalized = normalizeBorderEdge(edgeState);

      for (const owner of ["start", "end"] as const) {
        const contribution = owner === "start"
          ? normalized.start
          : normalized.end;
        if (!contribution) continue;

        const ownerCell = getOwnerCellForBorderEdge(edge, owner);
        if (!ownerCell || isCellHidden(ownerCell, hiddenRows, hiddenColumns)) continue;

        const projectedEdge = getProjectedVisibleEdge(
          edge,
          owner,
          ownerCell,
          rowCount,
          colCount,
          hiddenRows,
          hiddenColumns,
        );
        const projectedKey = createBorderEdgeKey(
          projectedEdge.axis,
          projectedEdge.line,
          projectedEdge.offset,
        );
        const current = result[projectedKey];
        if (!current || contribution.order >= current.order) {
          result[projectedKey] = {
            style: contribution.style,
            order: contribution.order,
          };
        }
      }
    }

    return result;
  }, [borderEdges, hiddenColumns, hiddenRows, layout.columnBoundaries.length, layout.rowBoundaries.length, merges]);
  const visibleBorderStyles = useMemo(
    () =>
      Object.fromEntries(
        Object.entries(visibleBorderEdges).map(([key, edge]) => [key, edge.style]),
      ) as Record<string, BorderStyle>,
    [visibleBorderEdges],
  );

  const lines = useMemo(() => {
    return Object.entries(visibleBorderEdges).flatMap(([key, edgeState]) => {
      const edge = parseBorderEdgeKey(key);
      if (!edge) return [];
      const style = edgeState.style;
      const rect = getBorderEdgeLayoutRect(layout, edge, style.width);
      if (!rect) return [];
      const joinedRect = getJoinedBorderRect(rect, edge, style, visibleBorderStyles, layout);

      return [{
        key,
        style: {
          ...rectToStyle(joinedRect),
          ...getBorderLineCss(style, edge.axis),
        },
      }];
    });
  }, [layout, visibleBorderEdges, visibleBorderStyles]);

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
