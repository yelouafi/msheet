import {
  createBorderEdgeKey,
  getOwnerCellForBorderEdge,
  isBorderEdgeInsideMergedRegion,
  normalizeBorderEdge,
  parseBorderEdgeKey,
  type BorderEdge,
  type BorderEdgeOwner,
  type BorderEdgeRef,
  type BorderStyle,
  type CellCoord,
  type MergeRegion,
} from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export interface BorderOverlayState {
  borderEdges: Record<string, BorderEdge>;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  merges: Record<string, MergeRegion>;
}

export interface ResolvedVisibleBorderEdge {
  style: BorderStyle;
  order: number;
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

export function getVisibleBorderEdges(
  {
    borderEdges,
    hiddenColumns,
    hiddenRows,
    merges,
  }: BorderOverlayState,
  layout: GridLayoutMetrics,
): Record<string, ResolvedVisibleBorderEdge> {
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
}
