import { useMemo, type CSSProperties } from "react";
import {
  COL_HEADER_HEIGHT,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  ROW_HEADER_WIDTH,
} from "../../engine/config";
import type { CellCoord, Worksheet } from "../../engine/core/types";
import {
  buildGridLayoutMetrics,
  expandLayoutRect,
  getCellAtSheetPoint,
  type GridLayoutMetrics,
  type LayoutRect,
} from "../../engine/layout";
import { useSpreadsheetStore } from "../../store/spreadsheet-store";

type SheetLayoutSource = Pick<Worksheet, "columnWidths" | "rowHeights"> | null | undefined;

interface ScrollViewport {
  getBoundingClientRect: () => DOMRect;
  scrollLeft: number;
  scrollTop: number;
}

export function buildSheetLayoutMetrics(
  rows: number,
  cols: number,
  sheet: SheetLayoutSource,
): GridLayoutMetrics {
  return buildGridLayoutMetrics({
    rows,
    cols,
    columnWidths: sheet?.columnWidths,
    rowHeights: sheet?.rowHeights,
    defaultColumnWidth: DEFAULT_COL_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  });
}

export function useActiveSheetLayoutMetrics(): GridLayoutMetrics {
  const rows = useSpreadsheetStore((s) => s.config.rows);
  const cols = useSpreadsheetStore((s) => s.config.cols);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const columnWidthsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.columnWidths ?? {}),
  );
  const rowHeightsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.rowHeights ?? {}),
  );

  return useMemo(
    () => buildSheetLayoutMetrics(rows, cols, {
      columnWidths: JSON.parse(columnWidthsKey) as Record<number, number>,
      rowHeights: JSON.parse(rowHeightsKey) as Record<number, number>,
    }),
    [activeSheetId, cols, columnWidthsKey, rowHeightsKey, rows],
  );
}

export function getCellFromClientPoint(
  layout: GridLayoutMetrics,
  viewport: ScrollViewport,
  clientX: number,
  clientY: number,
  clampToGrid: boolean = false,
): CellCoord | null {
  const point = getSheetPointFromClientPoint(viewport, clientX, clientY);
  return getCellAtSheetPoint(layout, point.x, point.y, clampToGrid);
}

export function getCenteredStrokeFrameRect(rect: LayoutRect, strokeWidth: number): LayoutRect {
  return expandLayoutRect(rect, strokeWidth / 2);
}

export function rectToStyle(rect: LayoutRect): CSSProperties {
  return {
    left: `${rect.left}px`,
    top: `${rect.top}px`,
    width: `${rect.width}px`,
    height: `${rect.height}px`,
  };
}

function getSheetPointFromClientPoint(
  viewport: ScrollViewport,
  clientX: number,
  clientY: number,
): { x: number; y: number } {
  const rect = viewport.getBoundingClientRect();
  return {
    x: clientX - rect.left - ROW_HEADER_WIDTH + viewport.scrollLeft,
    y: clientY - rect.top - COL_HEADER_HEIGHT + viewport.scrollTop,
  };
}
