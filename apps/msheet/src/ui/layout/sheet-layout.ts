import { useMemo, type CSSProperties } from "react";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./grid-constants";
import type { CellCoord, Worksheet } from "@msheet/core/types";
import {
  buildGridLayoutMetrics,
  expandLayoutRect,
  getCellAtSheetPoint,
  type GridLayoutMetrics,
  type LayoutRect,
} from "@msheet/grid-layout";
import { useSpreadsheetStore } from "../../store/spreadsheet-store";

type SheetLayoutSource =
  Pick<
    Worksheet,
    "columnWidths" | "rowHeights" | "hiddenColumns" | "hiddenRows" | "filteredRows"
  >
  | null
  | undefined;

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
  const effectiveHiddenRows = {
    ...(sheet?.hiddenRows ?? {}),
    ...(sheet?.filteredRows ?? {}),
  };

  return buildGridLayoutMetrics({
    rows,
    cols,
    columnWidths: sheet?.columnWidths,
    rowHeights: sheet?.rowHeights,
    hiddenColumns: sheet?.hiddenColumns,
    hiddenRows: effectiveHiddenRows,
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
  const hiddenColumnsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenColumns ?? {}),
  );
  const hiddenRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenRows ?? {}),
  );
  const filteredRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.filteredRows ?? {}),
  );

  return useMemo(
    () => buildSheetLayoutMetrics(rows, cols, {
      columnWidths: JSON.parse(columnWidthsKey) as Record<number, number>,
      rowHeights: JSON.parse(rowHeightsKey) as Record<number, number>,
      hiddenColumns: JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
      hiddenRows: JSON.parse(hiddenRowsKey) as Record<number, boolean>,
      filteredRows: JSON.parse(filteredRowsKey) as Record<number, boolean>,
    }),
    [activeSheetId, cols, columnWidthsKey, filteredRowsKey, hiddenColumnsKey, hiddenRowsKey, rowHeightsKey, rows],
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

export function snapThinStrokeRect(
  rect: LayoutRect,
  axis: "horizontal" | "vertical",
): LayoutRect {
  const thickness = axis === "horizontal" ? rect.height : rect.width;
  if (thickness > 1) return rect;

  const devicePixelRatio = typeof window === "undefined" ? 1 : (window.devicePixelRatio || 1);
  const snappedThickness = Math.max(1 / devicePixelRatio, Math.round(thickness * devicePixelRatio) / devicePixelRatio);
  const lateralStart = axis === "horizontal" ? rect.top : rect.left;
  const snappedLateralStart = Math.round(lateralStart * devicePixelRatio) / devicePixelRatio;

  return axis === "horizontal"
    ? {
        ...rect,
        top: snappedLateralStart,
        height: snappedThickness,
      }
    : {
        ...rect,
        left: snappedLateralStart,
        width: snappedThickness,
      };
}

function getSnappedThinSeamExtent(
  line: number,
  axis: "horizontal" | "vertical",
): { start: number; end: number } {
  const snapped = snapThinStrokeRect(
    axis === "horizontal"
      ? { left: 0, top: line - 0.5, width: 1, height: 1 }
      : { left: line - 0.5, top: 0, width: 1, height: 1 },
    axis,
  );

  return axis === "horizontal"
    ? {
        start: snapped.top,
        end: snapped.top + snapped.height,
      }
    : {
        start: snapped.left,
        end: snapped.left + snapped.width,
      };
}

export function coverGridSeamStrokeRect(
  rect: LayoutRect,
  axis: "horizontal" | "vertical",
): LayoutRect {
  if (axis === "horizontal") {
    const start = getSnappedThinSeamExtent(rect.left, "vertical").start;
    const end = getSnappedThinSeamExtent(rect.left + rect.width, "vertical").end;
    return {
      ...rect,
      left: start,
      width: end - start,
    };
  }

  const start = getSnappedThinSeamExtent(rect.top, "horizontal").start;
  const end = getSnappedThinSeamExtent(rect.top + rect.height, "horizontal").end;
  return {
    ...rect,
    top: start,
    height: end - start,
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
