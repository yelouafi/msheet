import {resolvedColorHex} from "@msheet/core/colors";
import type {ResolvedBorder} from "@msheet/core/types";
import {
  createBorderEdgeKey,
  getOwnerCellForBorderEdge,
  isBorderEdgeInsideMergedRegion,
  parseBorderEdgeKey,
  type BorderEdgeRef,
  type BorderEdgeOwner,
} from "@msheet/core/borders";
import type {
  BorderEdge,
  BorderStyle,
  CellCoord,
  MergeRegion,
} from "@msheet/core/types";
import {
  getBorderEdgeLayoutRect,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import type {
  OverlayCanvasCommand,
  OverlayLineStyle,
  OverlayStrokeAxis,
} from "./overlay-canvas";
import type { PlacedOverlayCanvasCommand } from "./overlay-commands";
import {
  coverGridSeamStrokeRect,
  snapThinStrokeRect,
} from "./stroke";
import {
  getSheetOverlayRenderGeometry,
  type GridRenderTransaction,
} from "./transaction";

export interface BorderOverlayKeys {
  borderEdgesKey: string;
  filteredRowsKey: string;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  mergesKey: string;
}

export interface BorderOverlayState {
  /** Use the captured layout instead of expanding outline ranges into maps. */
  visibilityFromLayout?: boolean;
  borderEdges: Record<string, BorderEdge | ResolvedBorder>;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  merges: Record<string, MergeRegion>;
}

export interface ResolvedVisibleBorderEdge {
  style: BorderStyle & {color: string};
  order: number;
}

export interface BorderOverlayCommandInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  state: BorderOverlayState;
}

const borderOverlayStateCache = new WeakMap<BorderOverlayKeys, BorderOverlayState>();

export function parseBorderOverlayState(keys: BorderOverlayKeys): BorderOverlayState {
  const cached = borderOverlayStateCache.get(keys);
  if (cached) return cached;
  const {
    borderEdgesKey,
    filteredRowsKey,
    hiddenColumnsKey,
    hiddenRowsKey,
    mergesKey,
  } = keys;

  const state = {
    borderEdges: JSON.parse(borderEdgesKey) as Record<string, BorderEdge>,
    hiddenColumns: JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
    hiddenRows: {
      ...(JSON.parse(hiddenRowsKey) as Record<number, boolean>),
      ...(JSON.parse(filteredRowsKey) as Record<number, boolean>),
    },
    merges: JSON.parse(mergesKey) as Record<string, MergeRegion>,
  };
  borderOverlayStateCache.set(keys, state);
  return state;
}

export function createBorderOverlayCommands({
  layout,
  renderTransaction,
  state,
}: BorderOverlayCommandInput): PlacedOverlayCanvasCommand[] {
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

    const axis: OverlayStrokeAxis = edge.axis;
    const lineStyle: OverlayLineStyle = style.lineStyle;
    const joinedRect = getJoinedBorderRect(rect, edge, style, visibleBorderStyles, layout);
    const geometry = getSheetOverlayRenderGeometry(renderTransaction, joinedRect, {
      anchorRect: rect,
    });
    if (!geometry?.visibleRect) return [];

    return {
      command: {
        axis,
        color: typeof style.color === "string" ? style.color : (() => {throw new TypeError("Border CSS requires resolved colors.");})(),
        kind: "line",
        lineStyle,
        rect: geometry.visibleRect,
        width: style.width,
      } satisfies OverlayCanvasCommand,
      stickyLeftOffset: geometry.stickyLeftOffset,
      stickyTopOffset: geometry.stickyTopOffset,
      stickyX: geometry.stickyX,
      stickyY: geometry.stickyY,
    };
  });
}

export function getVisibleBorderEdges(
  state: BorderOverlayState,
  layout: GridLayoutMetrics,
): Record<string, ResolvedVisibleBorderEdge> {
  const rowCount = Math.max(0, layout.rowBoundaries.length - 1);
  const colCount = Math.max(0, layout.columnBoundaries.length - 1);
  return getVisibleBorderEdgesForGrid(state, rowCount, colCount, state.visibilityFromLayout ? layout : undefined);
}

export function getVisibleBorderEdgesForGrid(
  {
    borderEdges,
    hiddenColumns,
    hiddenRows,
    merges,
  }: BorderOverlayState,
  rowCount: number,
  colCount: number,
  visibilityLayout?: GridLayoutMetrics,
): Record<string, ResolvedVisibleBorderEdge> {
  const result: Record<string, ResolvedVisibleBorderEdge> = {};

  for (const [key, edgeState] of Object.entries(borderEdges)) {
    const edge = parseBorderEdgeKey(key);
    if (!edge || isBorderEdgeInsideMergedRegion(merges, edge)) continue;

    const normalized = edgeState;

    for (const owner of ["start", "end"] as const) {
      const contribution = owner === "start"
        ? normalized.start
        : normalized.end;
      if (!contribution) continue;

      const ownerCell = getOwnerCellForBorderEdge(edge, owner);
      if (!ownerCell || (visibilityLayout
        ? visibilityLayout.rowBoundaries[ownerCell.row] === visibilityLayout.rowBoundaries[ownerCell.row + 1]
          || visibilityLayout.columnBoundaries[ownerCell.col] === visibilityLayout.columnBoundaries[ownerCell.col + 1]
        : isCellHidden(ownerCell, hiddenRows, hiddenColumns))) continue;

      const projectedEdge = getProjectedVisibleEdge(
        edge,
        owner,
        ownerCell,
        rowCount,
        colCount,
        hiddenRows,
        hiddenColumns,
        visibilityLayout,
      );
      const projectedKey = createBorderEdgeKey(
        projectedEdge.axis,
        projectedEdge.line,
        projectedEdge.offset,
      );
      const current = result[projectedKey];
      if (!current || contribution.order >= current.order) {
        result[projectedKey] = {
          style: {...contribution.style, color: typeof contribution.style.color === "string" ? contribution.style.color
            : "kind" in contribution.style.color ? (() => {throw new TypeError("Border overlay requires resolved colors.");})() : resolvedColorHex(contribution.style.color)},
          order: contribution.order,
        };
      }
    }
  }

  return result;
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
  boundaries?: number[],
): number {
  if (boundaries) {
    const value = boundaries[index + 1];
    let low = index + 1, high = count;
    while (low < high) {
      const middle = low + Math.ceil((high - low) / 2);
      if (boundaries[middle] === value) low = middle; else high = middle - 1;
    }
    return low;
  }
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
  visibilityLayout?: GridLayoutMetrics,
): BorderEdgeRef {
  if (edge.axis === "horizontal") {
    return owner === "start"
      ? {
          axis: "horizontal",
          line: findNextVisibleBoundary(ownerCell.row, hiddenRows, rowCount, visibilityLayout?.rowBoundaries),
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
        line: findNextVisibleBoundary(ownerCell.col, hiddenColumns, colCount, visibilityLayout?.columnBoundaries),
        offset: ownerCell.row,
      }
    : {
        axis: "vertical",
        line: ownerCell.col,
        offset: ownerCell.row,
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
