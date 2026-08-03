import { colToLetter } from "@msheet/core/cell-address";
import {
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
} from "@msheet/core/spreadsheet-defaults";
import type { CellFormat, WorksheetPrintSettings } from "@msheet/core/types";
import type {
  SpreadsheetPrintCellReadModel,
  SpreadsheetPrintReadModel,
  SpreadsheetPrintSheetReadModel,
} from "@msheet/session";

const MM_PER_CSS_PIXEL = 25.4 / 96;
const ROW_HEADING_WIDTH_PX = 42;
const COLUMN_HEADING_HEIGHT_PX = 24;

const PAPER_SIZES_MM = {
  letter: { width: 215.9, height: 279.4 },
  legal: { width: 215.9, height: 355.6 },
  tabloid: { width: 279.4, height: 431.8 },
  a3: { width: 297, height: 420 },
  a4: { width: 210, height: 297 },
  a5: { width: 148, height: 210 },
} as const;

const MARGIN_PRESETS_MM = {
  normal: { top: 19.05, right: 17.78, bottom: 19.05, left: 17.78 },
  narrow: { top: 12.7, right: 12.7, bottom: 12.7, left: 12.7 },
  wide: { top: 19.05, right: 25.4, bottom: 19.05, left: 25.4 },
} as const;

interface PrintAxisItem {
  index: number;
  size: number;
}

interface PrintAxisPartition {
  items: PrintAxisItem[];
  manualBreakBefore: boolean;
}

export interface SpreadsheetPrintPreviewCellViewModel {
  key: string;
  text: string;
  leftMm: number;
  topMm: number;
  widthMm: number;
  heightMm: number;
  backgroundColor: string;
  textColor: string;
  fontFamily?: string;
  fontSizePt: number;
  fontWeight: "normal" | "bold";
  fontStyle: "normal" | "italic";
  textDecoration: string;
  textAlign: "left" | "center" | "right";
  verticalAlign: "top" | "middle" | "bottom";
}

export interface SpreadsheetPrintPreviewColumnViewModel {
  index: number;
  label: string;
  leftMm: number;
  widthMm: number;
}

export interface SpreadsheetPrintPreviewRowViewModel {
  index: number;
  label: string;
  topMm: number;
  heightMm: number;
}

export interface SpreadsheetPrintPreviewPageViewModel {
  key: string;
  pageNumber: number;
  pageCount: number;
  sheetId: string;
  sheetName: string;
  paperWidthMm: number;
  paperHeightMm: number;
  contentLeftMm: number;
  contentTopMm: number;
  contentWidthMm: number;
  contentHeightMm: number;
  scale: number;
  printGridlines: boolean;
  printHeadings: boolean;
  manualRowBreakBefore: boolean;
  manualColumnBreakBefore: boolean;
  columns: SpreadsheetPrintPreviewColumnViewModel[];
  rows: SpreadsheetPrintPreviewRowViewModel[];
  cells: SpreadsheetPrintPreviewCellViewModel[];
}

export interface SpreadsheetPrintPreviewViewModel {
  pageCount: number;
  pages: SpreadsheetPrintPreviewPageViewModel[];
}

function resolvePaper(settings: WorksheetPrintSettings): { width: number; height: number } {
  const paper = settings.paperSize.kind === "preset"
    ? PAPER_SIZES_MM[settings.paperSize.id]
    : { width: settings.paperSize.widthMm, height: settings.paperSize.heightMm };
  const shortSide = Math.min(paper.width, paper.height);
  const longSide = Math.max(paper.width, paper.height);
  return settings.orientation === "landscape"
    ? { width: longSide, height: shortSide }
    : { width: shortSide, height: longSide };
}

function resolveMargins(settings: WorksheetPrintSettings, paper: { width: number; height: number }) {
  const requested = settings.margins.kind === "preset"
    ? MARGIN_PRESETS_MM[settings.margins.id]
    : {
        top: settings.margins.topMm,
        right: settings.margins.rightMm,
        bottom: settings.margins.bottomMm,
        left: settings.margins.leftMm,
      };
  const horizontalScale = Math.min(
    1,
    Math.max(0, paper.width - 10) / Math.max(1, requested.left + requested.right),
  );
  const verticalScale = Math.min(
    1,
    Math.max(0, paper.height - 10) / Math.max(1, requested.top + requested.bottom),
  );
  return {
    top: requested.top * verticalScale,
    right: requested.right * horizontalScale,
    bottom: requested.bottom * verticalScale,
    left: requested.left * horizontalScale,
  };
}

function getAxisItems(
  start: number,
  end: number,
  sizes: Record<number, number>,
  hidden: Record<number, boolean>,
  fallback: number,
): PrintAxisItem[] {
  const items: PrintAxisItem[] = [];
  for (let index = start; index <= end; index += 1) {
    if (hidden[index]) continue;
    items.push({ index, size: sizes[index] ?? fallback });
  }
  return items.length > 0 ? items : [{ index: start, size: fallback }];
}

function sumAxis(items: readonly PrintAxisItem[]): number {
  return items.reduce((sum, item) => sum + item.size, 0);
}

function resolveScale(
  settings: WorksheetPrintSettings,
  availableWidthPx: number,
  availableHeightPx: number,
  contentWidthPx: number,
  contentHeightPx: number,
): number {
  const widthScale = availableWidthPx / Math.max(1, contentWidthPx);
  const heightScale = availableHeightPx / Math.max(1, contentHeightPx);
  let scale = 1;
  switch (settings.scaling.kind) {
    case "percentage":
      scale = settings.scaling.percentage / 100;
      break;
    case "fit-width":
      scale = widthScale;
      break;
    case "fit-height":
      scale = heightScale;
      break;
    case "fit-page":
      scale = Math.min(widthScale, heightScale);
      break;
    case "actual":
      break;
  }
  return Math.min(4, Math.max(0.1, scale));
}

function partitionAxis(
  items: readonly PrintAxisItem[],
  capacity: number,
  manualBreaks: readonly number[],
): PrintAxisPartition[] {
  const partitions: PrintAxisPartition[] = [];
  let current: PrintAxisItem[] = [];
  let manualBreakBefore = false;
  let used = 0;
  for (const item of items) {
    const previous = current[current.length - 1];
    const hasManualBreak = previous !== undefined && manualBreaks.some((index) => (
      index > previous.index && index <= item.index
    ));
    if (current.length > 0 && (hasManualBreak || used + item.size > capacity)) {
      partitions.push({ items: current, manualBreakBefore });
      current = [];
      manualBreakBefore = hasManualBreak;
      used = 0;
    }
    current.push(item);
    used += item.size;
  }
  if (current.length > 0) partitions.push({ items: current, manualBreakBefore });
  return partitions;
}

function createCellViewModel(
  cell: SpreadsheetPrintCellReadModel,
  leftMm: number,
  topMm: number,
  widthMm: number,
  heightMm: number,
  scale: number,
): SpreadsheetPrintPreviewCellViewModel {
  const format: CellFormat = cell.format ?? {};
  return {
    key: `${cell.row},${cell.col}`,
    text: cell.text,
    leftMm,
    topMm,
    widthMm,
    heightMm,
    backgroundColor: format.bgColor ?? "transparent",
    textColor: format.textColor ?? "#111827",
    ...(format.fontFamily ? { fontFamily: format.fontFamily } : {}),
    fontSizePt: (format.fontSize ?? 13) * 0.75 * scale,
    fontWeight: format.bold ? "bold" : "normal",
    fontStyle: format.italic ? "italic" : "normal",
    textDecoration: [
      format.underline ? "underline" : "",
      format.strikethrough ? "line-through" : "",
    ].filter(Boolean).join(" ") || "none",
    textAlign: format.align ?? cell.textAlign,
    verticalAlign: format.verticalAlign ?? "middle",
  };
}

function createSheetPages(sheet: SpreadsheetPrintSheetReadModel) {
  const paper = resolvePaper(sheet.settings);
  const margins = resolveMargins(sheet.settings, paper);
  const availableWidthMm = Math.max(10, paper.width - margins.left - margins.right);
  const availableHeightMm = Math.max(10, paper.height - margins.top - margins.bottom);
  const availableWidthPx = availableWidthMm / MM_PER_CSS_PIXEL;
  const availableHeightPx = availableHeightMm / MM_PER_CSS_PIXEL;
  const pages: Omit<SpreadsheetPrintPreviewPageViewModel, "pageNumber" | "pageCount">[] = [];

  sheet.regions.forEach((region, regionIndex) => {
    const columns = getAxisItems(
      region.topLeft.col,
      region.bottomRight.col,
      sheet.columnWidths,
      sheet.hiddenColumns,
      DEFAULT_COL_WIDTH,
    );
    const hiddenRows = { ...sheet.hiddenRows };
    for (const [row, hidden] of Object.entries(sheet.filteredRows)) {
      if (hidden) hiddenRows[Number(row)] = true;
    }
    const rows = getAxisItems(
      region.topLeft.row,
      region.bottomRight.row,
      sheet.rowHeights,
      hiddenRows,
      DEFAULT_ROW_HEIGHT,
    );
    const headingWidth = sheet.settings.printHeadings ? ROW_HEADING_WIDTH_PX : 0;
    const headingHeight = sheet.settings.printHeadings ? COLUMN_HEADING_HEIGHT_PX : 0;
    const scale = resolveScale(
      sheet.settings,
      availableWidthPx,
      availableHeightPx,
      sumAxis(columns) + headingWidth,
      sumAxis(rows) + headingHeight,
    );
    const columnCapacity = Math.max(
      DEFAULT_COL_WIDTH,
      availableWidthPx / scale - headingWidth,
    );
    const rowCapacity = Math.max(
      DEFAULT_ROW_HEIGHT,
      availableHeightPx / scale - headingHeight,
    );
    const columnPages = partitionAxis(
      columns,
      columnCapacity,
      sheet.settings.manualColumnBreaks ?? [],
    );
    const rowPages = partitionAxis(
      rows,
      rowCapacity,
      sheet.settings.manualRowBreaks ?? [],
    );

    for (const rowPage of rowPages) {
      for (const columnPage of columnPages) {
        const pageRows = rowPage.items;
        const pageColumns = columnPage.items;
        const headingWidthMm = headingWidth * scale * MM_PER_CSS_PIXEL;
        const headingHeightMm = headingHeight * scale * MM_PER_CSS_PIXEL;
        const columnPositions = new Map<number, { left: number; width: number }>();
        const rowPositions = new Map<number, { top: number; height: number }>();
        let left = margins.left + headingWidthMm;
        const columnViewModels = pageColumns.map((column) => {
          const width = column.size * scale * MM_PER_CSS_PIXEL;
          const model = {
            index: column.index,
            label: colToLetter(column.index),
            leftMm: left,
            widthMm: width,
          };
          columnPositions.set(column.index, { left, width });
          left += width;
          return model;
        });
        let top = margins.top + headingHeightMm;
        const rowViewModels = pageRows.map((row) => {
          const height = row.size * scale * MM_PER_CSS_PIXEL;
          const model = {
            index: row.index,
            label: String(row.index + 1),
            topMm: top,
            heightMm: height,
          };
          rowPositions.set(row.index, { top, height });
          top += height;
          return model;
        });
        const cells = sheet.cells.flatMap((cell) => {
          const column = columnPositions.get(cell.col);
          const row = rowPositions.get(cell.row);
          return column && row
            ? [createCellViewModel(cell, column.left, row.top, column.width, row.height, scale)]
            : [];
        });

        pages.push({
          key: `${sheet.sheetId}:${regionIndex}:${pageRows[0]?.index ?? 0}:${pageColumns[0]?.index ?? 0}`,
          sheetId: sheet.sheetId,
          sheetName: sheet.sheetName,
          paperWidthMm: paper.width,
          paperHeightMm: paper.height,
          contentLeftMm: margins.left,
          contentTopMm: margins.top,
          contentWidthMm: availableWidthMm,
          contentHeightMm: availableHeightMm,
          scale,
          printGridlines: sheet.settings.printGridlines,
          printHeadings: sheet.settings.printHeadings,
          manualRowBreakBefore: rowPage.manualBreakBefore,
          manualColumnBreakBefore: columnPage.manualBreakBefore,
          columns: columnViewModels,
          rows: rowViewModels,
          cells,
        });
      }
    }
  });
  return pages;
}

export function createSpreadsheetPrintPreviewViewModel(
  readModel: SpreadsheetPrintReadModel,
): SpreadsheetPrintPreviewViewModel {
  const pages = readModel.sheets.flatMap(createSheetPages);
  return {
    pageCount: pages.length,
    pages: pages.map((page, index) => ({
      ...page,
      pageNumber: index + 1,
      pageCount: pages.length,
    })),
  };
}
