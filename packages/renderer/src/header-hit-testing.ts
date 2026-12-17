import {
  getCellAtSheetPoint,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import {
  getSheetPointFromSurfacePoint,
  type AxisHeaderRenderPane,
  type GridRenderTransaction,
  type RenderViewport,
} from "./transaction";

const HEADER_RESIZE_HIT_SLOP = 4;

export interface GridHeaderHitTestPoint {
  x: number;
  y: number;
}

export type GridHeaderHit =
  | { kind: "corner" }
  | { kind: "column"; col: number; resizeCol: number | null; resizeWidth: number }
  | { kind: "row"; row: number; resizeHeight: number; resizeRow: number | null };

export interface GridHeaderHitTestInput {
  layout: GridLayoutMetrics;
  point: GridHeaderHitTestPoint;
  renderTransaction: GridRenderTransaction;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export interface GridHeaderAxisPointInput {
  clampToGrid?: boolean;
  layout: GridLayoutMetrics;
  point: GridHeaderHitTestPoint;
  renderTransaction: GridRenderTransaction;
  viewport?: Pick<RenderViewport, "scrollLeft" | "scrollTop">;
}

export function hitTestGridHeader({
  layout,
  point,
  renderTransaction,
  viewport,
}: GridHeaderHitTestInput): GridHeaderHit | null {
  const chrome = renderTransaction.chrome;
  if (point.x >= 0 && point.x < (chrome?.rowOutlineGutterWidth ?? 0)
    || point.y >= 0 && point.y < (chrome?.columnOutlineGutterHeight ?? 0)) return null;
  if (isPointInsideRect(point, renderTransaction.cornerHeaderRect)) {
    return { kind: "corner" };
  }

  const columnPane = findHeaderPane(renderTransaction.columnHeaderPanes, point);
  if (columnPane) {
    const sheetOffset = getCurrentAxisSheetOffset(columnPane, renderTransaction, viewport);
    const sheetX = sheetOffset + point.x - columnPane.viewportRect.left;
    const col = getCellAtSheetPoint(layout, sheetX, 0)?.col ?? null;
    if (col === null) return null;

    const resizeCol = findAxisResizeTarget(
      layout.columnBoundaries,
      sheetOffset,
      point.x,
      columnPane.viewportRect.left,
    );

    return {
      kind: "column",
      col,
      resizeCol,
      resizeWidth: resizeCol === null ? 0 : getAxisItemSize(layout.columnBoundaries, resizeCol),
    };
  }

  const rowPane = findHeaderPane(renderTransaction.rowHeaderPanes, point);
  if (rowPane) {
    const sheetOffset = getCurrentAxisSheetOffset(rowPane, renderTransaction, viewport);
    const sheetY = sheetOffset + point.y - rowPane.viewportRect.top;
    const row = getCellAtSheetPoint(layout, 0, sheetY)?.row ?? null;
    if (row === null) return null;

    const resizeRow = findAxisResizeTarget(
      layout.rowBoundaries,
      sheetOffset,
      point.y,
      rowPane.viewportRect.top,
    );

    return {
      kind: "row",
      resizeHeight: resizeRow === null ? 0 : getAxisItemSize(layout.rowBoundaries, resizeRow),
      resizeRow,
      row,
    };
  }

  return null;
}

export function getGridHeaderColumnAtPoint({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: GridHeaderAxisPointInput): number | null {
  const pane = findHeaderPane(renderTransaction.columnHeaderPanes, {
    x: point.x,
    y: renderTransaction.cornerHeaderRect.top,
  });
  const x = pane
    ? getCurrentAxisSheetOffset(pane, renderTransaction, viewport)
      + point.x - pane.viewportRect.left
    : getSheetPointFromSurfacePoint(
        renderTransaction,
        point.x - renderTransaction.cornerHeaderRect.width,
        0,
        { viewport },
      ).x;

  return getCellAtSheetPoint(layout, x, 0, clampToGrid)?.col ?? null;
}

export function getGridHeaderRowAtPoint({
  clampToGrid = false,
  layout,
  point,
  renderTransaction,
  viewport,
}: GridHeaderAxisPointInput): number | null {
  const pane = findHeaderPane(renderTransaction.rowHeaderPanes, {
    x: renderTransaction.cornerHeaderRect.left,
    y: point.y,
  });
  const y = pane
    ? getCurrentAxisSheetOffset(pane, renderTransaction, viewport)
      + point.y - pane.viewportRect.top
    : getSheetPointFromSurfacePoint(
        renderTransaction,
        0,
        point.y - renderTransaction.cornerHeaderRect.height,
        { viewport },
      ).y;

  return getCellAtSheetPoint(layout, 0, y, clampToGrid)?.row ?? null;
}

function isPointInsideRect(point: GridHeaderHitTestPoint, rect: LayoutRect): boolean {
  return (
    point.x >= rect.left &&
    point.y >= rect.top &&
    point.x < rect.left + rect.width &&
    point.y < rect.top + rect.height
  );
}

function findHeaderPane(
  panes: readonly AxisHeaderRenderPane[],
  point: GridHeaderHitTestPoint,
): AxisHeaderRenderPane | null {
  return panes.find((pane) => isPointInsideRect(point, pane.viewportRect)) ?? null;
}

function getCurrentAxisSheetOffset(
  pane: AxisHeaderRenderPane,
  renderTransaction: GridRenderTransaction,
  viewport: Pick<RenderViewport, "scrollLeft" | "scrollTop"> | undefined,
): number {
  if (pane.frozen) return 0;
  if (renderTransaction.splitPane?.enabled) return pane.sheetOffset;

  return pane.axis === "column"
    ? (viewport?.scrollLeft ?? renderTransaction.viewport.scrollLeft) + renderTransaction.freeze.width
    : (viewport?.scrollTop ?? renderTransaction.viewport.scrollTop) + renderTransaction.freeze.height;
}

function findAxisResizeTarget(
  boundaries: readonly number[],
  sheetOffset: number,
  viewportCoordinate: number,
  viewportStart: number,
): number | null {
  const line = findFirstBoundaryAtOrAfter(
    boundaries,
    sheetOffset + viewportCoordinate - viewportStart,
  );
  const candidates = [line - 1, line, line + 1];
  const seen = new Set<number>();

  for (const candidate of candidates) {
    if (seen.has(candidate)) continue;
    seen.add(candidate);

    if (candidate <= 0 || candidate >= boundaries.length) continue;

    const boundary = boundaries[candidate];
    const previousBoundary = boundaries[candidate - 1];
    if (boundary === undefined || previousBoundary === undefined || boundary <= previousBoundary) {
      continue;
    }

    const viewportBoundary = viewportStart + boundary - sheetOffset;
    const followingSize = getAxisItemSize(boundaries, candidate);
    const tolerance = Math.min(HEADER_RESIZE_HIT_SLOP, (boundary - previousBoundary) / 4,
      followingSize > 0 ? followingSize / 4 : HEADER_RESIZE_HIT_SLOP);
    if (Math.abs(viewportCoordinate - viewportBoundary) <= tolerance) {
      return candidate - 1;
    }
  }

  return null;
}

function findFirstBoundaryAtOrAfter(boundaries: readonly number[], sheetCoordinate: number): number {
  let low = 1;
  let high = boundaries.length - 1;

  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if ((boundaries[mid] ?? 0) < sheetCoordinate) {
      low = mid + 1;
    } else {
      high = mid;
    }
  }

  return low;
}

function getAxisItemSize(boundaries: readonly number[], index: number): number {
  const start = boundaries[index] ?? 0;
  const end = boundaries[index + 1] ?? start;
  return Math.max(0, end - start);
}
