import type {Immutable} from "@msheet/core/owned-data";
import type { RectBounds } from "@msheet/core/bounds";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "@msheet/core/spreadsheet-defaults";
import type { GridLayoutMetrics, LayoutRect } from "@msheet/grid-layout";
import type { SpreadsheetPageLayoutReadModel } from "@msheet/session";
import {
  COLUMN_HEADING_HEIGHT_PX,
  HEADER_FOOTER_MIN_MARGIN_MM,
  MM_PER_CSS_PIXEL,
  ROW_HEADING_WIDTH_PX,
  getAxisItems,
  getLeadingRepeatIndex,
  hasHeaderFooterFields,
  partitionAxis,
  resolveMargins,
  resolvePaper,
  resolveScale,
  sumAxis,
  type PrintAxisItem as PageAxisItem,
} from "./print-preview-view-model";

export type GridPageViewMode = "normal" | "page-layout" | "page-break-preview";
export type GridPageBreakKind = "automatic" | "manual";

export interface GridPageBreakViewModel {
  axis: "column" | "row";
  index: number;
  kind: GridPageBreakKind;
  position: number;
  printAreaIndex: number;
}

export interface GridPageLayoutPageViewModel {
  key: string;
  pageNumber: number;
  printAreaIndex: number;
  rect: LayoutRect;
  marginRect: LayoutRect;
  sourceBounds: RectBounds;
  manualColumnBreakBefore: boolean;
  manualRowBreakBefore: boolean;
}

export interface GridPageLayoutPrintAreaViewModel {
  index: number;
  rect: LayoutRect;
  pageStartIndex: number;
  pageCount: number;
  rowPageCount: number;
  columnPageCount: number;
  columnBreaks: readonly GridPageBreakViewModel[];
  rowBreaks: readonly GridPageBreakViewModel[];
}

export interface GridPageLayoutViewModel {
  kind: "grid-page-layout";
  mode: GridPageViewMode;
  pageCount: number;
  pages: readonly GridPageLayoutPageViewModel[];
  printAreas: readonly GridPageLayoutPrintAreaViewModel[];
  printAreaRects: readonly LayoutRect[];
  printBounds: LayoutRect | null;
  breaks: readonly GridPageBreakViewModel[];
}

export interface CreateGridPageLayoutViewModelInput {
  layout: GridLayoutMetrics;
  mode: GridPageViewMode;
  sheet: Immutable<SpreadsheetPageLayoutReadModel> | null | undefined;
}

export const NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL: GridPageLayoutViewModel = Object.freeze({
  kind: "grid-page-layout",
  mode: "normal",
  pageCount: 0,
  pages: Object.freeze([]),
  printAreas: Object.freeze([]),
  printAreaRects: Object.freeze([]),
  printBounds: null,
  breaks: Object.freeze([]),
});

function getAxisBoundary(boundaries: readonly number[], index: number): number {
  if (boundaries.length === 0) return 0;
  return boundaries[Math.max(0, Math.min(boundaries.length - 1, index))] ?? 0;
}

function getPageRect(
  layout: GridLayoutMetrics,
  region: RectBounds,
  rows: readonly PageAxisItem[],
  columns: readonly PageAxisItem[],
): { rect: LayoutRect; sourceBounds: RectBounds } {
  const startRow = rows[0]?.index ?? region.topLeft.row;
  const endRow = rows[rows.length - 1]?.index ?? startRow;
  const startColumn = columns[0]?.index ?? region.topLeft.col;
  const endColumn = columns[columns.length - 1]?.index ?? startColumn;
  const left = getAxisBoundary(layout.columnBoundaries, startColumn);
  const right = getAxisBoundary(layout.columnBoundaries, endColumn + 1);
  const top = getAxisBoundary(layout.rowBoundaries, startRow);
  const bottom = getAxisBoundary(layout.rowBoundaries, endRow + 1);
  return {
    rect: {
      left,
      top,
      width: Math.max(1, right - left),
      height: Math.max(1, bottom - top),
    },
    sourceBounds: {
      topLeft: { row: startRow, col: startColumn },
      bottomRight: { row: endRow, col: endColumn },
    },
  };
}

function getRegionRect(layout: GridLayoutMetrics, region: RectBounds): LayoutRect {
  const left = getAxisBoundary(layout.columnBoundaries, region.topLeft.col);
  const right = getAxisBoundary(layout.columnBoundaries, region.bottomRight.col + 1);
  const top = getAxisBoundary(layout.rowBoundaries, region.topLeft.row);
  const bottom = getAxisBoundary(layout.rowBoundaries, region.bottomRight.row + 1);
  return {
    left,
    top,
    width: Math.max(1, right - left),
    height: Math.max(1, bottom - top),
  };
}

function insetPageRect(
  rect: LayoutRect,
  paper: { width: number; height: number },
  margins: { top: number; right: number; bottom: number; left: number },
): LayoutRect {
  const left = Math.min(rect.width / 2, rect.width * (margins.left / paper.width));
  const right = Math.min(rect.width / 2, rect.width * (margins.right / paper.width));
  const top = Math.min(rect.height / 2, rect.height * (margins.top / paper.height));
  const bottom = Math.min(rect.height / 2, rect.height * (margins.bottom / paper.height));
  return {
    left: rect.left + left,
    top: rect.top + top,
    width: Math.max(1, rect.width - left - right),
    height: Math.max(1, rect.height - top - bottom),
  };
}

function unionRects(rects: readonly LayoutRect[]): LayoutRect | null {
  if (rects.length === 0) return null;
  const left = Math.min(...rects.map((rect) => rect.left));
  const top = Math.min(...rects.map((rect) => rect.top));
  const right = Math.max(...rects.map((rect) => rect.left + rect.width));
  const bottom = Math.max(...rects.map((rect) => rect.top + rect.height));
  return { left, top, width: right - left, height: bottom - top };
}

export function createGridPageLayoutViewModel({
  layout,
  mode,
  sheet,
}: CreateGridPageLayoutViewModelInput): GridPageLayoutViewModel {
  if (mode === "normal" || !sheet) {
    return mode === "normal"
      ? NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL
      : { ...NORMAL_GRID_PAGE_LAYOUT_VIEW_MODEL, mode };
  }

  const settings = sheet.settings;
  const paper = resolvePaper(settings);
  const requestedMargins = resolveMargins(settings, paper);
  const margins = {
    ...requestedMargins,
    top: hasHeaderFooterFields(settings.headerFooter?.header)
      ? Math.max(HEADER_FOOTER_MIN_MARGIN_MM, requestedMargins.top)
      : requestedMargins.top,
    bottom: hasHeaderFooterFields(settings.headerFooter?.footer)
      ? Math.max(HEADER_FOOTER_MIN_MARGIN_MM, requestedMargins.bottom)
      : requestedMargins.bottom,
  };
  const availableWidthPx = Math.max(
    10,
    paper.width - margins.left - margins.right,
  ) / MM_PER_CSS_PIXEL;
  const availableHeightPx = Math.max(
    10,
    paper.height - margins.top - margins.bottom,
  ) / MM_PER_CSS_PIXEL;
  const hiddenRows = { ...sheet.hiddenRows };
  for (const [row, hidden] of Object.entries(sheet.filteredRows)) {
    if (hidden) hiddenRows[Number(row)] = true;
  }
  const pages: GridPageLayoutPageViewModel[] = [];
  const breaks: GridPageBreakViewModel[] = [];
  const printAreaRects = sheet.regions.map((region) => getRegionRect(layout, region));
  const printAreas: GridPageLayoutPrintAreaViewModel[] = [];

  sheet.regions.forEach((region, regionIndex) => {
    const pageStartIndex = pages.length;
    const areaBreaksByKey = new Map<string, GridPageBreakViewModel>();
    const repeatColumns = settings.repeatColumns
      ? getAxisItems(
          settings.repeatColumns.start,
          settings.repeatColumns.end,
          sheet.columnWidths,
          sheet.hiddenColumns,
          DEFAULT_COL_WIDTH,
          false,
        )
      : [];
    const repeatColumnIndices = new Set(repeatColumns.map((column) => column.index));
    const columns = getAxisItems(
      region.topLeft.col,
      region.bottomRight.col,
      sheet.columnWidths,
      sheet.hiddenColumns,
      DEFAULT_COL_WIDTH,
    ).filter((column) => !repeatColumnIndices.has(column.index));
    const repeatRows = settings.repeatRows
      ? getAxisItems(
          settings.repeatRows.start,
          settings.repeatRows.end,
          sheet.rowHeights,
          hiddenRows,
          DEFAULT_ROW_HEIGHT,
          false,
        )
      : [];
    const repeatRowIndices = new Set(repeatRows.map((row) => row.index));
    const rows = getAxisItems(
      region.topLeft.row,
      region.bottomRight.row,
      sheet.rowHeights,
      hiddenRows,
      DEFAULT_ROW_HEIGHT,
    ).filter((row) => !repeatRowIndices.has(row.index));
    const headingWidth = settings.printHeadings ? ROW_HEADING_WIDTH_PX : 0;
    const headingHeight = settings.printHeadings ? COLUMN_HEADING_HEIGHT_PX : 0;
    const scale = resolveScale(
      settings,
      availableWidthPx,
      availableHeightPx,
      sumAxis(repeatColumns) + sumAxis(columns) + headingWidth,
      sumAxis(repeatRows) + sumAxis(rows) + headingHeight,
    );
    const columnCapacity = Math.max(
      DEFAULT_COL_WIDTH,
      availableWidthPx / scale - headingWidth - sumAxis(repeatColumns),
    );
    const rowCapacity = Math.max(
      DEFAULT_ROW_HEIGHT,
      availableHeightPx / scale - headingHeight - sumAxis(repeatRows),
    );
    const columnPages = partitionAxis(
      columns,
      columnCapacity,
      settings.manualColumnBreaks ?? [],
      getLeadingRepeatIndex(repeatColumns, columns),
    );
    const rowPages = partitionAxis(
      rows,
      rowCapacity,
      settings.manualRowBreaks ?? [],
      getLeadingRepeatIndex(repeatRows, rows),
    );

    for (const [rowPageIndex, rowPage] of rowPages.entries()) {
      for (const [columnPageIndex, columnPage] of columnPages.entries()) {
        const geometry = getPageRect(layout, region, rowPage.items, columnPage.items);
        const pageNumber = pages.length + 1;
        pages.push({
          key: `${sheet.sheetId}:${regionIndex}:${rowPageIndex}:${columnPageIndex}`,
          pageNumber,
          printAreaIndex: regionIndex,
          rect: geometry.rect,
          marginRect: insetPageRect(geometry.rect, paper, margins),
          sourceBounds: geometry.sourceBounds,
          manualColumnBreakBefore: columnPage.manualBreakBefore,
          manualRowBreakBefore: rowPage.manualBreakBefore,
        });

        if (columnPageIndex > 0 || columnPage.manualBreakBefore) {
          const index = geometry.sourceBounds.topLeft.col;
          const key = `${regionIndex}:column:${index}`;
          const kind = columnPage.manualBreakBefore ? "manual" : "automatic";
          const previous = areaBreaksByKey.get(key);
          if (!previous || kind === "manual") {
            areaBreaksByKey.set(key, {
              axis: "column",
              index,
              kind,
              position: getAxisBoundary(layout.columnBoundaries, index),
              printAreaIndex: regionIndex,
            });
          }
        }
        if (rowPageIndex > 0 || rowPage.manualBreakBefore) {
          const index = geometry.sourceBounds.topLeft.row;
          const key = `${regionIndex}:row:${index}`;
          const kind = rowPage.manualBreakBefore ? "manual" : "automatic";
          const previous = areaBreaksByKey.get(key);
          if (!previous || kind === "manual") {
            areaBreaksByKey.set(key, {
              axis: "row",
              index,
              kind,
              position: getAxisBoundary(layout.rowBoundaries, index),
              printAreaIndex: regionIndex,
            });
          }
        }
      }
    }

    const areaBreaks = [...areaBreaksByKey.values()].sort((left, right) => (
      left.axis.localeCompare(right.axis) || left.position - right.position
    ));
    breaks.push(...areaBreaks);
    printAreas.push({
      index: regionIndex,
      rect: printAreaRects[regionIndex]!,
      pageStartIndex,
      pageCount: rowPages.length * columnPages.length,
      rowPageCount: rowPages.length,
      columnPageCount: columnPages.length,
      columnBreaks: areaBreaks.filter((pageBreak) => pageBreak.axis === "column"),
      rowBreaks: areaBreaks.filter((pageBreak) => pageBreak.axis === "row"),
    });
  });

  return {
    kind: "grid-page-layout",
    mode,
    pageCount: pages.length,
    pages,
    printAreas,
    printAreaRects,
    printBounds: unionRects(printAreaRects),
    breaks: breaks.sort((left, right) => (
      left.printAreaIndex - right.printAreaIndex
      || left.axis.localeCompare(right.axis)
      || left.position - right.position
    )),
  };
}
