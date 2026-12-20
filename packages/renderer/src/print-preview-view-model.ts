import {normalizeCellIndent} from "@msheet/core/cell-format";
import {getRepeatFillLayout, type RepeatFillLayout} from "./repeat-fill-layout";
import {SHEET_CELL_PADDING_X, SHEET_CELL_INDENT_WIDTH} from "./sheet-canvas-types";
import {getCellTextLineLayout, getCellTextIndentSide, getCellTextIndentWidth, type CellTextIndentSide, getHiddenGridBoundaries, type PaintedTextSpan} from "./cell-text-line-layout";
import {getCanvasCellLineHeight, getCanvasCellTextSize, resolveCanvasCellTextSegments} from "./sheet-canvas-cell-style";
import {getCanvasRichTextLines} from "./sheet-canvas-rich-text";
import {CANVAS_CELL_FONT_FAMILY} from "./cell-text-font";
import type {PrintTextFont} from "./print-text-font";
import type {Immutable} from "@msheet/core/owned-data";
import { colToLetter } from "@msheet/core/cell-address";
import {
  createChartPointRenderViewModel,
  type ChartRenderViewModel,
} from "@msheet/charts";
import { normalizeBounds } from "@msheet/core/bounds";
import { parseBorderEdgeKey } from "@msheet/core/borders";
import {
  DEFAULT_COL_WIDTH, SHEET_TEXT_COLUMN_CAP,
} from "@msheet/core/spreadsheet-defaults";
import type {
  BorderLineStyle,
  CellFormat,
  ConcreteCellFormat,
  CellWrapStyle,
  WorksheetHeaderFooterField,
  WorksheetHeaderFooterSections,
  WorksheetPrintSettings,
} from "@msheet/core/types";
import type {
  SpreadsheetPrintCellReadModel as MutableSpreadsheetPrintCellReadModel,
  SpreadsheetPrintReadModel as MutableSpreadsheetPrintReadModel,
  SpreadsheetPrintSheetReadModel as MutableSpreadsheetPrintSheetReadModel,
} from "@msheet/session";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "./hyperlink-style";
import { getVisibleBorderEdgesForGrid } from "./border-overlay";
import {getPivotTableCellStyle} from "./pivot-table-cell-style";
import {getSpreadsheetTableCellStyle, type SpreadsheetTableCellStyle} from "@msheet/core/table-cell-style";
import {
  getConditionalFormatIconViewModel,
  getConditionalFormatIconSlotWidth,
  type ConditionalFormatIconViewModel,
} from "./conditional-format-icon";

import {getSheetTextOverflowClipRect} from "./sheet-text-overflow-clip";
import {createCenterAcrossSelectionRunResolver, plainCenter} from "./center-across-selection";

export const MM_PER_CSS_PIXEL = 25.4 / 96;
export const ROW_HEADING_WIDTH_PX = 42;
export const COLUMN_HEADING_HEIGHT_PX = 24;
const HEADER_FOOTER_BAND_HEIGHT_MM = 6;
export const HEADER_FOOTER_MIN_MARGIN_MM = 14;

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

export interface PrintAxisItem {
  index: number;
  size: number;
}

export interface PrintAxisPartition {
  items: PrintAxisItem[];
  manualBreakBefore: boolean;
}

export interface SpreadsheetPrintPreviewContext {
  measureTextWidthPx(text: string, font: PrintTextFont): number;
  /** Optional host preview limits; failures never return partial pages. */
  maxPages?: number;
  maxAxisItems?: number;
  workbookName?: string;
  now?: Date;
  locale?: string;
  timeZone?: string;
}

export interface SpreadsheetPrintPreviewHeaderFooterItemViewModel {
  key: string;
  location: "header" | "footer";
  alignment: "left" | "center" | "right";
  text: string;
  leftMm: number;
  topMm: number;
  widthMm: number;
  heightMm: number;
}

export interface SpreadsheetPrintPreviewTextSegment {
  text: string;
  font: PrintTextFont;
  textColor: string;
  textDecoration: string;
  baselineShiftPt: number;
  /** Nominal run size, including the print scale, before script glyph reduction. */
  nominalSizePt: number;
  /** Grid rule on nominal size, scaled; script glyphs do not reduce the line height. */
  lineHeightPt: number;
}

export interface SpreadsheetPrintPreviewCellViewModel {
  key: string;
  hasContent: boolean;
  hidden: boolean;
  row: number;
  col: number;
  text: string;
  fill?: SpreadsheetPrintCellReadModel["fill"];
  segments?: readonly SpreadsheetPrintPreviewTextSegment[];
  leftMm: number;
  topMm: number;
  widthMm: number;
  heightMm: number;
  backgroundColor: string;
  textColor: string;
  fontFamily: string;
  mergedText?: SpreadsheetPrintPreviewTextViewModel;
  fontSizePt: number;
  lineHeightPt: number;
  fontWeight: "normal" | "bold";
  fontStyle: "normal" | "italic";
  textDecoration: string;
  textAlign: "left" | "center" | "right";
  verticalAlign: "top" | "middle" | "bottom";
  wrapStyle: CellWrapStyle;
  isMerged: boolean;
  mergeClipped: boolean;
  dataBar?: SpreadsheetPrintPreviewDataBarViewModel;
  iconSet?: SpreadsheetPrintPreviewIconSetViewModel;
  structuredStyleKind?: "table" | "pivot-table";
}

/** Non-merged text has independent sheet placement and a page-window clip. */
export interface SpreadsheetPrintPreviewTextViewModel extends Pick<SpreadsheetPrintPreviewCellViewModel,
  "key" | "row" | "col" | "text" | "fill" | "segments" | "topMm" | "heightMm" | "textColor" | "fontFamily" | "fontSizePt" | "lineHeightPt" |
  "fontWeight" | "fontStyle" | "textDecoration" | "verticalAlign" | "wrapStyle"> {
  fillLayout?: RepeatFillLayout;
  paintTextAlign: "left" | "center" | "right";
  textPaddingMm: number;
  textBoxLeftMm: number;
  textBoxWidthMm: number;

  clipLeftMm: number;
  clipWidthMm: number;
}

/** Private working geometry, never copied back from a page window. */
interface PrintCellLayout extends SpreadsheetPrintPreviewCellViewModel {
  isNumeric?: boolean;
  fillLayout?: RepeatFillLayout;
  paintTextAlign: "left" | "center" | "right";
  textPaddingMm: number;
  textBoxLeftMm: number;
  textBoxWidthMm: number;
  textClipLeftMm: number;
  textClipWidthMm: number;
  textInsetLeftMm: number;
  textIndentMm: number;
  fillInsetLeftMm: number;
  fillPaddingMm: number;
}

function projectCell(layout: PrintCellLayout): SpreadsheetPrintPreviewCellViewModel {
  const {isNumeric: _numeric, paintTextAlign, textPaddingMm, textBoxLeftMm, textBoxWidthMm,
    textClipLeftMm, textClipWidthMm, textInsetLeftMm: _inset, textIndentMm: _indent, fillInsetLeftMm: _fillInset, fillPaddingMm: _fillPadding, fillLayout, ...cell} = layout;
  return {...cell, ...(cell.isMerged ? {mergedText: {
    key: cell.key, row: cell.row, col: cell.col, text: cell.text, topMm: 0, heightMm: cell.heightMm,
    ...(cell.segments ? {segments: cell.segments} : {}),
    textColor: cell.textColor, fontFamily: cell.fontFamily, fontSizePt: cell.fontSizePt, lineHeightPt: cell.lineHeightPt,
    fontWeight: cell.fontWeight, fontStyle: cell.fontStyle, textDecoration: cell.textDecoration,
    verticalAlign: cell.verticalAlign, wrapStyle: cell.wrapStyle, paintTextAlign, textPaddingMm,
    ...(fillLayout ? {fillLayout: shiftRepeatFillLayout(fillLayout, -cell.leftMm), fill: cell.fill} : {}),
    textBoxLeftMm: textBoxLeftMm - cell.leftMm, textBoxWidthMm,
    clipLeftMm: textClipLeftMm - cell.leftMm, clipWidthMm: textClipWidthMm,
  }} : {})};
}

export interface SpreadsheetPrintPreviewIconSetViewModel
  extends ConditionalFormatIconViewModel {
  offsetLeftMm: number;
  offsetTopMm: number;
  sizeMm: number;
}

export interface SpreadsheetPrintPreviewDataBarViewModel {
  direction: "positive" | "negative";
  color: string;
  offsetLeftMm: number;
  offsetTopMm: number;
  widthMm: number;
  heightMm: number;
  axis?: {
    color: string;
    offsetLeftMm: number;
    widthMm: number;
  };
}

export interface SpreadsheetPrintPreviewBorderViewModel {
  key: string;
  axis: "horizontal" | "vertical";
  color: string;
  lineStyle: BorderLineStyle;
  thicknessPx: number;
  leftMm: number;
  topMm: number;
  widthMm: number;
  heightMm: number;
}

export type SpreadsheetPrintPreviewWarningKind =
  | "clipped-sheet-object"
  | "unsupported-sheet-object";

export type SpreadsheetPrintPreviewUnsupportedObjectKind = "slicer" | "timeline";

export interface SpreadsheetPrintPreviewWarningViewModel {
  key: string;
  kind: SpreadsheetPrintPreviewWarningKind;
  objectId: string;
  objectName: string;
  objectKind: "chart" | "image" | SpreadsheetPrintPreviewUnsupportedObjectKind;
  sheetId: string;
  sheetName: string;
}

export interface SpreadsheetPrintPreviewSheetObjectViewModel {
  id: string;
  name: string;
  kind: "chart" | "image" | "unsupported";
  chartViewModel?: ChartRenderViewModel;
  imageDataUrl?: string;
  imageDescription?: string;
  unsupportedKind?: SpreadsheetPrintPreviewUnsupportedObjectKind;
  leftMm: number;
  topMm: number;
  widthMm: number;
  heightMm: number;
  sourceOffsetLeftMm: number;
  sourceOffsetTopMm: number;
  sourceWidthMm: number;
  sourceHeightMm: number;
  clipped: boolean;
  zIndex: number;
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
  gridlines: {
    vertical: {key: string; leftMm: number; topMm: number; heightMm: number}[];
    horizontal: {key: string; leftMm: number; topMm: number; widthMm: number}[];
  };
  printHeadings: boolean;
  manualRowBreakBefore: boolean;
  manualColumnBreakBefore: boolean;
  headerFooterItems: SpreadsheetPrintPreviewHeaderFooterItemViewModel[];
  borders: SpreadsheetPrintPreviewBorderViewModel[];
  columns: SpreadsheetPrintPreviewColumnViewModel[];
  rows: SpreadsheetPrintPreviewRowViewModel[];
  cells: SpreadsheetPrintPreviewCellViewModel[];
  fills: {key: string; leftMm: number; topMm: number; widthMm: number; heightMm: number; backgroundColor: string}[];
  texts: SpreadsheetPrintPreviewTextViewModel[];
  sheetObjects: SpreadsheetPrintPreviewSheetObjectViewModel[];
  warnings: SpreadsheetPrintPreviewWarningViewModel[];
}

interface PrintHeaderFooterItemDraft extends Omit<
  SpreadsheetPrintPreviewHeaderFooterItemViewModel,
  "key" | "text"
> {
  field: WorksheetHeaderFooterField;
}

interface PrintPreviewPageDraft extends Omit<
  SpreadsheetPrintPreviewPageViewModel,
  "pageNumber" | "pageCount" | "headerFooterItems"
> {
  headerFooterFields: PrintHeaderFooterItemDraft[];
}

export interface SpreadsheetPrintPreviewViewModel {
  pageCount: number;
  pages: SpreadsheetPrintPreviewPageViewModel[];
  warnings: SpreadsheetPrintPreviewWarningViewModel[];
}

export function resolvePaper(settings: Immutable<WorksheetPrintSettings>): { width: number; height: number } {
  const paper = settings.paperSize.kind === "preset"
    ? PAPER_SIZES_MM[settings.paperSize.id]
    : { width: settings.paperSize.widthMm, height: settings.paperSize.heightMm };
  const shortSide = Math.min(paper.width, paper.height);
  const longSide = Math.max(paper.width, paper.height);
  return settings.orientation === "landscape"
    ? { width: longSide, height: shortSide }
    : { width: shortSide, height: longSide };
}

export function resolveMargins(settings: Immutable<WorksheetPrintSettings>, paper: { width: number; height: number }) {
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

export function hasHeaderFooterFields(sections: WorksheetHeaderFooterSections | undefined): boolean {
  return Boolean(sections?.left || sections?.center || sections?.right);
}

function createHeaderFooterFieldDrafts(
  settings: Immutable<WorksheetPrintSettings>,
  paper: { width: number; height: number },
  margins: { top: number; right: number; bottom: number; left: number },
): PrintHeaderFooterItemDraft[] {
  const fields: PrintHeaderFooterItemDraft[] = [];
  const contentWidth = Math.max(1, paper.width - margins.left - margins.right);
  const slotWidth = contentWidth / 3;
  const locations = ["header", "footer"] as const;
  const alignments = ["left", "center", "right"] as const;
  for (const location of locations) {
    const sections = settings.headerFooter?.[location];
    for (const [index, alignment] of alignments.entries()) {
      const field = sections?.[alignment];
      if (!field) continue;
      fields.push({
        location,
        alignment,
        field,
        leftMm: margins.left + slotWidth * index,
        topMm: location === "header"
          ? Math.max(2, (margins.top - HEADER_FOOTER_BAND_HEIGHT_MM) / 2)
          : paper.height - margins.bottom
            + Math.max(0, (margins.bottom - HEADER_FOOTER_BAND_HEIGHT_MM) / 2),
        widthMm: slotWidth,
        heightMm: HEADER_FOOTER_BAND_HEIGHT_MM,
      });
    }
  }
  return fields;
}

function resolveHeaderFooterFieldText(
  field: WorksheetHeaderFooterField,
  page: { pageNumber: number; pageCount: number; sheetName: string },
  context: Required<Pick<SpreadsheetPrintPreviewContext, "workbookName" | "now" | "locale">>
    & Pick<SpreadsheetPrintPreviewContext, "timeZone">,
): string {
  switch (field.kind) {
    case "text":
      return field.text;
    case "page-number":
      return String(page.pageNumber);
    case "page-count":
      return String(page.pageCount);
    case "workbook-name":
      return context.workbookName;
    case "sheet-name":
      return page.sheetName;
    case "date":
      return new Intl.DateTimeFormat(context.locale, {
        dateStyle: "short",
        ...(context.timeZone ? { timeZone: context.timeZone } : {}),
      }).format(context.now);
    case "time":
      return new Intl.DateTimeFormat(context.locale, {
        timeStyle: "short",
        ...(context.timeZone ? { timeZone: context.timeZone } : {}),
      }).format(context.now);
  }
}

export function getAxisItems(
  start: number,
  end: number,
  sizes: Record<number, number>,
  hidden: Record<number, boolean>,
  fallback: number,
  fallbackWhenEmpty = true,
): PrintAxisItem[] {
  const items: PrintAxisItem[] = [];
  for (let index = start; index <= end; index += 1) {
    if (hidden[index]) continue;
    items.push({ index, size: sizes[index] ?? fallback });
  }
  return items.length > 0 || !fallbackWhenEmpty
    ? items
    : [{ index: start, size: fallback }];
}

export function sumAxis(items: readonly PrintAxisItem[]): number {
  return items.reduce((sum, item) => sum + item.size, 0);
}

export function getLeadingRepeatIndex(
  repeatedItems: readonly PrintAxisItem[],
  contentItems: readonly PrintAxisItem[],
): number | undefined {
  const firstContent = contentItems[0];
  if (!firstContent) return undefined;
  let leadingIndex: number | undefined;
  for (const item of repeatedItems) {
    if (item.index < firstContent.index) leadingIndex = item.index;
  }
  return leadingIndex;
}

export function resolveScale(
  settings: Immutable<WorksheetPrintSettings>,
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

export function partitionAxis(
  items: readonly PrintAxisItem[],
  capacity: number,
  manualBreaks: readonly number[],
  leadingIndex?: number,
): PrintAxisPartition[] {
  if (items.length === 0) return [{ items: [], manualBreakBefore: false }];
  const partitions: PrintAxisPartition[] = [];
  let current: PrintAxisItem[] = [];
  let manualBreakBefore = false;
  let used = 0;
  let previousIndex = leadingIndex;
  for (const item of items) {
    const previous = previousIndex;
    const hasManualBreak = previous !== undefined && manualBreaks.some((index) => (
      index > previous && index <= item.index
    ));
    if (current.length === 0 && partitions.length === 0 && hasManualBreak) {
      partitions.push({ items: [], manualBreakBefore: false });
      manualBreakBefore = true;
    }
    if (current.length > 0 && (hasManualBreak || used + item.size > capacity)) {
      partitions.push({ items: current, manualBreakBefore });
      current = [];
      manualBreakBefore = hasManualBreak;
      used = 0;
    }
    current.push(item);
    used += item.size;
    previousIndex = item.index;
  }
  if (current.length > 0) partitions.push({ items: current, manualBreakBefore });
  return partitions;
}

/** Text padding is applied inside this box by PrintText. Icons always occupy
 * its left side; indent removes width from its resolved side. */
function getPrintTextBox(rect: {left: number; width: number}, iconInset: number, indent: number, side: CellTextIndentSide) {
  return {textBoxLeftMm: rect.left + iconInset + (side === "left" ? indent : 0),
    textBoxWidthMm: Math.max(0, rect.width - iconInset - indent)};
}

function createCellViewModel(
  cell: SpreadsheetPrintCellReadModel,
  leftMm: number,
  topMm: number,
  widthMm: number,
  heightMm: number,
  scale: number,
  options: {
    key?: string;
    text?: string;
    hideText?: boolean;
    isMerged?: boolean;
    mergeClipped?: boolean;
    iconSlotHeightPx?: number;
    structuredStyle?: {
      kind: "table" | "pivot-table";
      style: SpreadsheetTableCellStyle;
    };
  } = {},
): PrintCellLayout {
  const format: ConcreteCellFormat = cell.format ?? {};
  const isMerged = options.isMerged === true;
  const structuredStyle = options.structuredStyle?.style;
  const hidden = cell.hidden === true || structuredStyle?.hidden === true;
  const dataBar = hidden
    ? undefined
    : createDataBarViewModel(format, widthMm, heightMm, scale);
  const iconSet = hidden
    ? undefined
    : createIconSetViewModel(format, heightMm, scale);
  const textInsetLeftMm = format.iconSet
    ? getConditionalFormatIconSlotWidth(options.iconSlotHeightPx ?? heightMm / (scale * MM_PER_CSS_PIXEL)) * scale * MM_PER_CSS_PIXEL : 0;
  // The icon slot clips ink; indent moves text within that clip.
  const textIndentMm = getCellTextIndentWidth(getCellTextIndentSide(cell.textAlign, format.align), format.indent) * scale * MM_PER_CSS_PIXEL;
  const hideText = hidden || options.hideText === true || format.dataBar?.showValue === false || format.iconSet?.showValue === false;
  const text = hideText ? "" : options.text ?? cell.text;
  const textColor = hidden ? "#111827" : cell.textColor ?? format.textColor ?? structuredStyle?.textColor
    ?? cell.defaultTextColor ?? (cell.hyperlink ? DEFAULT_HYPERLINK_TEXT_COLOR : "#111827");
  const baseCell = {input: "", value: null, format, hyperlink: cell.hyperlink};
  const segments: SpreadsheetPrintPreviewTextSegment[] | undefined = cell.runs && !hideText && !cell.fill && text === cell.text
    ? resolveCanvasCellTextSegments(baseCell, cell.runs, textColor, !!structuredStyle?.bold, scale).map(segment => ({
      text: segment.text,
      font: {family: segment.fontFamily, sizePt: segment.fontSize * 0.75,
        weight: segment.fontWeight === 700 ? "bold" : "normal", style: segment.fontStyle},
      textColor: segment.textColor,
      textDecoration: [segment.underline ? "underline" : "", segment.strikethrough ? "line-through" : ""].filter(Boolean).join(" ") || "none",
      baselineShiftPt: segment.baselineShift * 0.75,
      nominalSizePt: segment.nominalSize * 0.75,
      lineHeightPt: segment.lineHeight * 0.75,
    })) : undefined;
  return {
    key: options.key ?? `${cell.row},${cell.col}`,
    row: cell.row,
    col: cell.col,
    hasContent: cell.hasContent,
    hidden,
    text,
    ...(segments ? {segments} : {}),
    ...(cell.fill && !hideText
      && (options.text ?? cell.text) === cell.text ? {fill: cell.fill} : {}),
    leftMm,
    topMm,
    widthMm,
    heightMm,
    backgroundColor: hidden
      ? "transparent"
      : format.bgColor
        ?? structuredStyle?.backgroundColor
        ?? (isMerged ? "#ffffff" : "transparent"),
    textColor,
    fontFamily: format.fontFamily ?? CANVAS_CELL_FONT_FAMILY,
    isNumeric: cell.isNumeric,
    paintTextAlign: cell.textAlign,
    textPaddingMm: SHEET_CELL_PADDING_X * scale * MM_PER_CSS_PIXEL,
    ...getPrintTextBox({left: leftMm, width: widthMm}, textInsetLeftMm, textIndentMm,
      getCellTextIndentSide(cell.textAlign, format.align)),
    fontSizePt: getCanvasCellTextSize(baseCell) * 0.75 * scale,
    lineHeightPt: getCanvasCellLineHeight(baseCell) * 0.75 * scale,
    fontWeight: format.bold || structuredStyle?.bold ? "bold" : "normal",
    fontStyle: format.italic ? "italic" : "normal",
    textDecoration: [
      (format.underline ?? cell.hyperlink) ? "underline" : "",
      format.strikethrough ? "line-through" : "",
    ].filter(Boolean).join(" ") || "none",
    textAlign: cell.textAlign,
    verticalAlign: format.verticalAlign ?? "middle",
    wrapStyle: format.wrapStyle ?? (isMerged ? "clip" : "overflow"),
    textClipLeftMm: leftMm + textInsetLeftMm,
    textClipWidthMm: Math.max(0, widthMm - textInsetLeftMm),
    textInsetLeftMm,
    textIndentMm,
    fillInsetLeftMm: textInsetLeftMm + (normalizeCellIndent(format.indent) ?? 0) * SHEET_CELL_INDENT_WIDTH * scale * MM_PER_CSS_PIXEL,
    fillPaddingMm: SHEET_CELL_PADDING_X * scale * MM_PER_CSS_PIXEL,
    isMerged,
    mergeClipped: options.mergeClipped === true,
    ...(dataBar ? { dataBar } : {}),
    ...(iconSet ? { iconSet } : {}),
    ...(options.structuredStyle
      ? { structuredStyleKind: options.structuredStyle.kind }
      : {}),
  };
}

function createIconSetViewModel(
  format: CellFormat,
  heightMm: number,
  scale: number,
): SpreadsheetPrintPreviewIconSetViewModel | undefined {
  if (!format.iconSet) return undefined;
  const iconViewModel = getConditionalFormatIconViewModel(format.iconSet);
  const insetMm = 3 * scale * MM_PER_CSS_PIXEL;
  const sizeMm = Math.min(14 * scale * MM_PER_CSS_PIXEL, Math.max(0, heightMm - (insetMm * 2)));
  if (sizeMm <= 0) return undefined;
  return {
    ...iconViewModel,
    offsetLeftMm: insetMm,
    offsetTopMm: (heightMm - sizeMm) / 2,
    sizeMm,
  };
}

function createDataBarViewModel(
  format: CellFormat,
  widthMm: number,
  heightMm: number,
  scale: number,
): SpreadsheetPrintPreviewDataBarViewModel | undefined {
  const dataBar = format.dataBar;
  if (!dataBar) return undefined;

  const horizontalInsetMm = 2 * scale * MM_PER_CSS_PIXEL;
  const verticalInsetMm = 3 * scale * MM_PER_CSS_PIXEL;
  const availableWidthMm = Math.max(0, widthMm - (horizontalInsetMm * 2));
  const availableHeightMm = Math.max(0, heightMm - (verticalInsetMm * 2));
  if (availableWidthMm <= 0 || availableHeightMm <= 0) return undefined;

  const axisOffsetLeftMm = horizontalInsetMm + (availableWidthMm * dataBar.axisRatio);
  const sideWidthMm = dataBar.direction === "negative"
    ? availableWidthMm * dataBar.axisRatio
    : availableWidthMm * (1 - dataBar.axisRatio);
  const barWidthMm = dataBar.ratio > 0
    ? Math.max(scale * MM_PER_CSS_PIXEL, sideWidthMm * dataBar.ratio)
    : 0;
  const offsetLeftMm = dataBar.direction === "negative"
    ? axisOffsetLeftMm - barWidthMm
    : axisOffsetLeftMm;

  return {
    direction: dataBar.direction,
    color: dataBar.color,
    offsetLeftMm,
    offsetTopMm: verticalInsetMm,
    widthMm: barWidthMm,
    heightMm: availableHeightMm,
    ...(dataBar.axisRatio > 0 && dataBar.axisRatio < 1
      ? {
          axis: {
            color: dataBar.axisColor,
            offsetLeftMm: axisOffsetLeftMm,
            widthMm: scale * MM_PER_CSS_PIXEL,
          },
        }
      : {}),
  };
}

function getStructuredCellStyle(
  sheet: SpreadsheetPrintSheetReadModel,
  cell: SpreadsheetPrintCellReadModel,
): {
  kind: "table" | "pivot-table";
  style: SpreadsheetTableCellStyle;
} | undefined {
  const pivotStyle = getPivotTableCellStyle(cell.pivotTableStyle);
  if (pivotStyle) return { kind: "pivot-table", style: pivotStyle };
  const tableStyle = getSpreadsheetTableCellStyle(sheet.tables, {
    row: cell.row,
    col: cell.col,
  });
  return tableStyle ? { kind: "table", style: tableStyle } : undefined;
}

function countVisibleAxisItems(
  start: number,
  end: number,
  hidden: Record<number, boolean>,
): number {
  let count = 0;
  for (let index = start; index <= end; index += 1) {
    if (!hidden[index]) count += 1;
  }
  return count;
}

function hasRightTextIndent(cell: SpreadsheetPrintCellReadModel): boolean {
  return getCellTextIndentSide(cell.textAlign, cell.format?.align) === "right"
    && getCellTextIndentWidth("right", cell.format?.indent) > 0;
}

/** Right indent and fill belong to the full merge; page fragments project and clip them. */
function createMergedTextLayouts(sheet: SpreadsheetPrintSheetReadModel, hiddenRows: Record<number, boolean>,
  scale: number, measure: SpreadsheetPrintPreviewContext["measureTextWidthPx"]) {
  const layouts = new Map<string, PrintCellLayout>();
  const cells = new Map(sheet.cells.map(cell => [`${cell.row},${cell.col}`, cell]));
  for (const [key, merge] of Object.entries(sheet.merges)) {
    const bounds = normalizeBounds(merge), anchor = cells.get(`${bounds.topLeft.row},${bounds.topLeft.col}`);
    if (!anchor || hiddenRows[anchor.row]) continue;
    const rightIndented = hasRightTextIndent(anchor);
    const numericOverflow = anchor.isNumeric && anchor.textAlign === "right" && anchor.format?.wrapStyle === "overflow"
      && !/[\r\n]/.test(anchor.text);
    if (!anchor.fill && !rightIndented && !numericOverflow) continue;
    const width = sumAxis(getAxisItems(bounds.topLeft.col, bounds.bottomRight.col,
      sheet.columnWidths, sheet.hiddenColumns, DEFAULT_COL_WIDTH, false)) * scale * MM_PER_CSS_PIXEL;
    const height = sumAxis(getAxisItems(bounds.topLeft.row, bounds.bottomRight.row,
      sheet.rowHeights, hiddenRows, sheet.defaultRowHeight, false)) * scale * MM_PER_CSS_PIXEL;
    const cell = createCellViewModel(anchor, 0, 0, width, height, scale,
      {isMerged: true, structuredStyle: getStructuredCellStyle(sheet, anchor)});
    applyPrintRepeatFill(cell, {left: 0, width}, measure);
    if (anchor.fill && (sheet.hiddenColumns[anchor.col] || !cell.fillLayout)) continue;
    if (numericOverflow && !cell.fill) {
      cell.paintTextAlign = getCellTextLineLayout({align: cell.textAlign, wrapStyle: cell.wrapStyle,
        left: 0, width, paddingX: cell.textPaddingMm, indent: cell.textIndentMm, iconSlot: cell.textInsetLeftMm,
        clipLeft: cell.textClipLeftMm, clipRight: cell.textClipLeftMm + cell.textClipWidthMm,
        canOverflowLeft: false, isNumeric: cell.isNumeric, lineWidth: Math.max(...getPrintLineWidths(cell, measure)),
      }).paintAlign;
      if (cell.paintTextAlign !== cell.textAlign) Object.assign(cell, getPrintTextBox({left: 0, width}, cell.textInsetLeftMm, 0, null));
    }
    if (!anchor.fill && !rightIndented && cell.paintTextAlign === cell.textAlign) continue;
    layouts.set(key, cell);
  }
  return layouts;
}

function createMergedCellViewModels(
  sheet: SpreadsheetPrintSheetReadModel,
  pageRows: readonly PrintAxisItem[],
  pageColumns: readonly PrintAxisItem[],
  rowPositions: ReadonlyMap<number, { top: number; height: number }>,
  columnPositions: ReadonlyMap<number, { left: number; width: number }>,
  hiddenRows: Record<number, boolean>,
  scale: number,
  mergedTextLayouts: ReadonlyMap<string, PrintCellLayout>,
): PrintCellLayout[] {
  const cellsByKey = new Map(sheet.cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
  return Object.entries(sheet.merges).flatMap(([key, merge]) => {
    const bounds = normalizeBounds(merge);
    const fragmentRows = pageRows.filter((row) => (
      row.index >= bounds.topLeft.row && row.index <= bounds.bottomRight.row
    ));
    const fragmentColumns = pageColumns.filter((column) => (
      column.index >= bounds.topLeft.col && column.index <= bounds.bottomRight.col
    ));
    if (fragmentRows.length === 0 || fragmentColumns.length === 0) return [];

    const anchor = cellsByKey.get(`${bounds.topLeft.row},${bounds.topLeft.col}`) ?? {
      row: bounds.topLeft.row,
      col: bounds.topLeft.col,
      text: "",
      hasContent: false,
      textAlign: "left" as const,
    };
    const rightIndented = !anchor.fill && hasRightTextIndent(anchor);
    const rowRects = fragmentRows.flatMap((row) => {
      const rect = rowPositions.get(row.index);
      return rect ? [rect] : [];
    });
    const columnGroups: PrintAxisItem[][] = [];
    for (const column of fragmentColumns) {
      const previous = columnGroups.at(-1);
      const gap = previous && sumAxis(getAxisItems(previous.at(-1)!.index + 1, column.index - 1,
        sheet.columnWidths, sheet.hiddenColumns, DEFAULT_COL_WIDTH, false));
      if (previous && (!rightIndented || gap === 0)) previous.push(column);
      else columnGroups.push([column]);
    }
    return columnGroups.flatMap((fragmentColumns, fragmentIndex) => {
      const columnRects = fragmentColumns.flatMap((column) => {
        const rect = columnPositions.get(column.index);
        return rect ? [rect] : [];
      });
      if (rowRects.length === 0 || columnRects.length === 0) return [];
      const left = Math.min(...columnRects.map((rect) => rect.left));
      const right = Math.max(...columnRects.map((rect) => rect.left + rect.width));
      const top = Math.min(...rowRects.map((rect) => rect.top));
      const bottom = Math.max(...rowRects.map((rect) => rect.top + rect.height));
      const anchorVisible = rowPositions.has(bounds.topLeft.row)
        && columnPositions.has(bounds.topLeft.col);
      const totalVisibleRows = countVisibleAxisItems(
        bounds.topLeft.row,
        bounds.bottomRight.row,
        hiddenRows,
      );
      const totalVisibleColumns = countVisibleAxisItems(
        bounds.topLeft.col,
        bounds.bottomRight.col,
        sheet.hiddenColumns,
      );
      const cell = createCellViewModel(
        anchor,
        left,
        top,
        right - left,
        bottom - top,
        scale,
        {
          key: columnGroups.length === 1 ? `${key}:merge` : `${key}:merge:${fragmentIndex}`,
          hideText: !anchorVisible && !(rightIndented && rowPositions.has(bounds.topLeft.row)),
          isMerged: true,
          mergeClipped: fragmentRows.length < totalVisibleRows
            || fragmentColumns.length < totalVisibleColumns,
          // Text reserves the full merge's icon slot; the page fragment still clips vertically.
          iconSlotHeightPx: sumAxis(getAxisItems(bounds.topLeft.row, bounds.bottomRight.row,
            sheet.rowHeights, hiddenRows, sheet.defaultRowHeight, false)),
          structuredStyle: getStructuredCellStyle(sheet, anchor),
        },
      );
      if (!fragmentColumns.some(column => column.index === bounds.topLeft.col)) delete cell.iconSet;
      const textOwner = mergedTextLayouts.get(key);
      if (textOwner && rowPositions.has(bounds.topLeft.row)) {
        const precedingWidth = sumAxis(getAxisItems(bounds.topLeft.col, fragmentColumns[0]!.index - 1,
          sheet.columnWidths, sheet.hiddenColumns, DEFAULT_COL_WIDTH, false)) * scale * MM_PER_CSS_PIXEL;
        const shift = left - precedingWidth;
        if (textOwner.fillLayout) {
          cell.text = textOwner.text;
          delete cell.segments;
          cell.fill = textOwner.fill;
          cell.fillLayout = shiftRepeatFillLayout(textOwner.fillLayout, shift);
        }
        cell.paintTextAlign = textOwner.paintTextAlign;
        cell.textPaddingMm = textOwner.textPaddingMm;
        cell.textInsetLeftMm = textOwner.textInsetLeftMm;
        cell.textIndentMm = textOwner.textIndentMm;
        cell.textBoxLeftMm = textOwner.textBoxLeftMm + shift;
        cell.textBoxWidthMm = textOwner.textBoxWidthMm;
        cell.textClipLeftMm = Math.max(left, textOwner.textClipLeftMm + shift);
        cell.textClipWidthMm = Math.max(0, Math.min(right,
          textOwner.textClipLeftMm + textOwner.textClipWidthMm + shift) - cell.textClipLeftMm);
      }
      return [cell];
    });
  });
}

function getHorizontalBorderTop(
  line: number,
  rows: ReadonlyMap<number, { top: number; height: number }>,
): number | undefined {
  const next = rows.get(line);
  if (next) return next.top;
  const previous = rows.get(line - 1);
  return previous ? previous.top + previous.height : undefined;
}

function getVerticalBorderLeft(
  line: number,
  columns: ReadonlyMap<number, { left: number; width: number }>,
): number | undefined {
  const next = columns.get(line);
  if (next) return next.left;
  const previous = columns.get(line - 1);
  return previous ? previous.left + previous.width : undefined;
}

function createBorderViewModels(
  sheet: SpreadsheetPrintSheetReadModel,
  rowPositions: ReadonlyMap<number, { top: number; height: number }>,
  columnPositions: ReadonlyMap<number, { left: number; width: number }>,
  hiddenRows: Record<number, boolean>,
  scale: number,
): SpreadsheetPrintPreviewBorderViewModel[] {
  const visibleEdges = getVisibleBorderEdgesForGrid({
    borderEdges: sheet.borderEdges,
    hiddenColumns: sheet.hiddenColumns,
    hiddenRows,
    merges: sheet.merges,
  }, sheet.rowLimit, sheet.columnLimit);
  return Object.entries(visibleEdges).flatMap(([
    key,
    edgeState,
  ]): SpreadsheetPrintPreviewBorderViewModel[] => {
    const edge = parseBorderEdgeKey(key);
    if (!edge) return [];
    const thicknessPx = Math.max(
      edgeState.style.lineStyle === "double" ? 3 : 1,
      edgeState.style.width * scale,
    );
    if (edge.axis === "horizontal") {
      const column = columnPositions.get(edge.offset);
      const top = getHorizontalBorderTop(edge.line, rowPositions);
      return column && top !== undefined
        ? [{
            key,
            axis: edge.axis,
            color: edgeState.style.color,
            lineStyle: edgeState.style.lineStyle,
            thicknessPx,
            leftMm: column.left,
            topMm: top,
            widthMm: column.width,
            heightMm: 0,
          }]
        : [];
    }
    const row = rowPositions.get(edge.offset);
    const left = getVerticalBorderLeft(edge.line, columnPositions);
    return row && left !== undefined
      ? [{
          key,
          axis: edge.axis,
          color: edgeState.style.color,
          lineStyle: edgeState.style.lineStyle,
          thicknessPx,
          leftMm: left,
          topMm: row.top,
          widthMm: 0,
          heightMm: row.height,
        }]
      : [];
  });
}

function isCoordInMerge(
  sheet: SpreadsheetPrintSheetReadModel,
  row: number,
  col: number,
): boolean {
  return Object.values(sheet.merges).some((merge) => {
    const bounds = normalizeBounds(merge);
    return row >= bounds.topLeft.row
      && row <= bounds.bottomRight.row
      && col >= bounds.topLeft.col
      && col <= bounds.bottomRight.col;
  });
}

function createPageCellViewModels(
  sheet: SpreadsheetPrintSheetReadModel,
  pageRows: readonly PrintAxisItem[],
  pageColumns: readonly PrintAxisItem[],
  rowPositions: ReadonlyMap<number, { top: number; height: number }>,
  columnPositions: ReadonlyMap<number, { left: number; width: number }>,
  hiddenRows: Record<number, boolean>,
  scale: number,
  fillRunsByRow: ReadonlyMap<number, readonly SpreadsheetPrintSheetReadModel["fillRuns"][number][]>,
  mergedTextLayouts: ReadonlyMap<string, PrintCellLayout>,
): PrintCellLayout[] {
  const cells: PrintCellLayout[] = [];
  const representedCoords = new Set<string>();

  for (const cell of sheet.cells) {
    if (isCoordInMerge(sheet, cell.row, cell.col)) continue;
    const column = columnPositions.get(cell.col);
    const row = rowPositions.get(cell.row);
    if (!column || !row) continue;
    cells.push(createCellViewModel(
      cell,
      column.left,
      row.top,
      column.width,
      row.height,
      scale,
      { structuredStyle: getStructuredCellStyle(sheet, cell) },
    ));
    representedCoords.add(`${cell.row},${cell.col}`);
  }

  for (const row of pageRows) {
    const rowRect = rowPositions.get(row.index);
    if (!rowRect) continue;
    for (const column of pageColumns) {
      const key = `${row.index},${column.index}`;
      if (representedCoords.has(key) || isCoordInMerge(sheet, row.index, column.index)) {
        continue;
      }
      const tableStyle = getSpreadsheetTableCellStyle(sheet.tables, {
        row: row.index,
        col: column.index,
      });
      if (!tableStyle || (tableStyle.backgroundColor === null && !tableStyle.hidden)) {
        continue;
      }
      const columnRect = columnPositions.get(column.index);
      if (!columnRect) continue;
      const fill = fillRunsByRow.get(row.index)?.find(run => run.startCol <= column.index && run.endCol >= column.index);
      cells.push(createCellViewModel(
        {
          row: row.index,
          col: column.index,
          text: "",
          hasContent: false,
          textAlign: "left",
          ...(fill ? {format: {bgColor: fill.backgroundColor}} : {}),
        },
        columnRect.left,
        rowRect.top,
        columnRect.width,
        rowRect.height,
        scale,
        { structuredStyle: { kind: "table", style: tableStyle } },
      ));
      representedCoords.add(key);
    }
  }

  cells.push(...createMergedCellViewModels(
    sheet,
    pageRows,
    pageColumns,
    rowPositions,
    columnPositions,
    hiddenRows,
    scale,
    mergedTextLayouts,
  ));
  return cells;
}

function shiftRepeatFillLayout(layout: RepeatFillLayout, shift: number): RepeatFillLayout {
  return {...layout, beforeLeft: layout.beforeLeft + shift, fillLeft: layout.fillLeft + shift,
    afterLeft: layout.afterLeft + shift, right: layout.right + shift};
}

function applyPrintRepeatFill(cell: PrintCellLayout, rect: {left: number; width: number},
  measure: SpreadsheetPrintPreviewContext["measureTextWidthPx"]) {
  const font: PrintTextFont = {family: cell.fontFamily, sizePt: cell.fontSizePt, weight: cell.fontWeight, style: cell.fontStyle};
  // Count in pixel space before translating to page coordinates: subtracting
  // large millimetre offsets can turn an exact six-glyph gap into 5.999… glyphs.
  const pixelLayout = getRepeatFillLayout(cell.text, cell.fill,
    cell.fillPaddingMm / MM_PER_CSS_PIXEL + cell.fillInsetLeftMm / MM_PER_CSS_PIXEL,
    rect.width / MM_PER_CSS_PIXEL - cell.fillPaddingMm / MM_PER_CSS_PIXEL,
    text => measure(text, font));
  if (!pixelLayout) return;
  cell.fillLayout = {...pixelLayout,
    beforeLeft: rect.left + pixelLayout.beforeLeft * MM_PER_CSS_PIXEL,
    fillLeft: rect.left + pixelLayout.fillLeft * MM_PER_CSS_PIXEL,
    afterLeft: rect.left + pixelLayout.afterLeft * MM_PER_CSS_PIXEL,
    right: rect.left + pixelLayout.right * MM_PER_CSS_PIXEL};
  cell.paintTextAlign = "left";
  cell.textPaddingMm = cell.fillPaddingMm;
  cell.textInsetLeftMm = cell.fillInsetLeftMm;
  cell.textIndentMm = 0;
  cell.textBoxLeftMm = rect.left + cell.textInsetLeftMm;
  cell.textBoxWidthMm = Math.max(0, rect.width - cell.textInsetLeftMm);
  cell.textClipLeftMm = cell.textBoxLeftMm;
  cell.textClipWidthMm = cell.textBoxWidthMm;
}

function getPrintLineWidths(cell: PrintCellLayout, measure: SpreadsheetPrintPreviewContext["measureTextWidthPx"]) {
  const font: PrintTextFont = {family: cell.fontFamily, sizePt: cell.fontSizePt, weight: cell.fontWeight, style: cell.fontStyle};
  return cell.segments
    ? getCanvasRichTextLines(cell.text, cell.segments.map(segment => ({...segment, lineHeight: 0})), 0)
      .map(line => line.pieces.reduce((width, piece) => width + measure(piece.text, piece.segment.font), 0) * MM_PER_CSS_PIXEL)
    : cell.text.split(/\r?\n/).map(text => measure(text, font) * MM_PER_CSS_PIXEL);
}

interface PrintSheetTextLayout {
  cell: PrintCellLayout;
  spans: PaintedTextSpan[];
}

/** Layout once at this region's scale, before pages/windows are projected. */
function createSheetTextLayout(sheet: SpreadsheetPrintSheetReadModel, region: SpreadsheetPrintSheetReadModel["regions"][number],
  scale: number, measure: SpreadsheetPrintPreviewContext["measureTextWidthPx"]) {
  const boundaries = [0];
  for (let col = 0; col < sheet.columnLimit; col++) boundaries.push(boundaries[col]! +
    (sheet.hiddenColumns[col] ? 0 : Math.max(0, sheet.columnWidths[col] ?? DEFAULT_COL_WIDTH)) * scale * MM_PER_CSS_PIXEL);
  const blocks = [{start: region.topLeft.col, end: region.bottomRight.col}, ...(sheet.settings.repeatColumns ? [sheet.settings.repeatColumns] : [])];
  const rows = [{start: region.topLeft.row, end: region.bottomRight.row}, ...(sheet.settings.repeatRows ? [sheet.settings.repeatRows] : [])];
  const models = [...sheet.cells, ...sheet.contextCells].sort((a, b) => a.row - b.row || a.col - b.col).filter(cell =>
    rows.some(range => cell.row >= range.start && cell.row <= range.end)
    && blocks.some(range => cell.col >= range.start - SHEET_TEXT_COLUMN_CAP && cell.col <= range.end + SHEET_TEXT_COLUMN_CAP)
    && !sheet.hiddenRows[cell.row] && !sheet.filteredRows[cell.row]
    && boundaries[cell.col + 1]! > boundaries[cell.col]!
    && !isCoordInMerge(sheet, cell.row, cell.col))
    .map(cell => createCellViewModel(cell, boundaries[cell.col]!, 0, boundaries[cell.col + 1]! - boundaries[cell.col]!,
      (sheet.rowHeights[cell.row] ?? sheet.defaultRowHeight) * scale * MM_PER_CSS_PIXEL, scale,
      {structuredStyle: getStructuredCellStyle(sheet, cell)}));
  const byCoord = new Map(models.map(cell => [`${cell.row},${cell.col}`, cell]));
  const readCells = new Map([...sheet.cells, ...sheet.contextCells].map(cell => [`${cell.row},${cell.col}`, cell]));
  const runs = createCenterAcrossSelectionRunResolver({columnBoundaries: boundaries, readCell: (row, col) => {
    const cell = readCells.get(`${row},${col}`);
    return {centerAcrossSelection: cell?.centerAcrossSelection === true, hasContent: cell?.hasContent ?? false,
      isMerged: isCoordInMerge(sheet, row, col), plainCenter: plainCenter(cell?.format)};
  }});
  const rowRanges = new Map<number, {start: number; end: number}[]>();
  for (const cell of models) {
    const ranges = rowRanges.get(cell.row) ?? [];
    const range = ranges.at(-1);
    if (range && cell.col <= range.end + 1) range.end = cell.col;
    else ranges.push({start: cell.col, end: cell.col});
    rowRanges.set(cell.row, ranges);
  }
  // Resolve ownership before any overflow scan, including empty-formula owners.
  // The neighbour callback only consults the memoized follower set.
  for (const [row, ranges] of rowRanges) for (const range of ranges) runs.ensureRow(row, range.start, range.end);
  const resolveCell = (row: number, col: number) => {
    // Zero-width physical columns consume the context cap, but block no text.
    if (boundaries[col] === boundaries[col + 1]) return {hasContent: false, isMerged: false};
    const cell = byCoord.get(`${row},${col}`);
    return {hasContent: cell?.hasContent ?? false, isMerged: isCoordInMerge(sheet, row, col),
      hidden: cell?.hidden, dataBar: cell?.dataBar, iconSet: cell?.iconSet, isRunFollower: runs.isFollower(row, col)};
  };
  const rowSpans = new Map<number, PaintedTextSpan[]>();
  const layouts: PrintSheetTextLayout[] = [];
  for (const cell of models) {
    if (!cell.text && !cell.fill) continue;
    const run = runs.ownerRun(cell.row, cell.col);
    const rect = run ?? {left: cell.leftMm, width: cell.widthMm};
    Object.assign(cell, getPrintTextBox(rect, cell.textInsetLeftMm, cell.textIndentMm,
      getCellTextIndentSide(cell.textAlign, readCells.get(`${cell.row},${cell.col}`)?.format?.align)));
    if (run) rowSpans.set(cell.row, [...(rowSpans.get(cell.row) ?? []), {left: run.left, right: run.left + run.width}]);
    const scan = (textAlign: typeof cell.textAlign) => getSheetTextOverflowClipRect({
      columnBoundaries: boundaries, bounds: {topLeft: {row: cell.row, col: cell.col}, bottomRight: {row: cell.row, col: run?.endCol ?? cell.col}},
      rect, resolveCell, textAlign, wrapStyle: cell.wrapStyle,
    });
    const setClip = (clip: {left: number; width: number}) => {
      cell.textClipLeftMm = cell.textInsetLeftMm > 0
        ? Math.max(clip.left, cell.leftMm + cell.textInsetLeftMm) : clip.left;
      cell.textClipWidthMm = Math.max(0, clip.left + clip.width - cell.textClipLeftMm);
    };
    const overflowClip = scan(cell.textAlign);
    setClip(overflowClip);
    const widths = getPrintLineWidths(cell, measure);
    const placement = (align: typeof cell.textAlign, lineWidth: number) => getCellTextLineLayout({
      align, wrapStyle: cell.wrapStyle, left: rect.left, width: rect.width, paddingX: cell.textPaddingMm,
      indent: cell.textIndentMm, iconSlot: cell.textInsetLeftMm, clipLeft: cell.textClipLeftMm,
      clipRight: cell.textClipLeftMm + cell.textClipWidthMm, canOverflowLeft: overflowClip.left < cell.leftMm, isNumeric: cell.isNumeric, lineWidth,
    });
    cell.paintTextAlign = placement(cell.textAlign, Math.max(...widths)).paintAlign;
    if (cell.paintTextAlign !== cell.textAlign) {
      Object.assign(cell, getPrintTextBox(rect, cell.textInsetLeftMm, 0, null));
    }
    applyPrintRepeatFill(cell, rect, measure);
    const spans = cell.fillLayout ? [{left: cell.fillLayout.beforeLeft, right: cell.fillLayout.right}]
      : widths.map(width => placement(cell.textAlign, width)).filter(span => span.right > span.left);
    layouts.push({cell, spans});
    if (cell.wrapStyle === "overflow" && spans.some(span => span.left < rect.left || span.right > rect.left + rect.width)
      && Math.max(...widths) > Math.max(0, rect.width - cell.textPaddingMm * 2 - cell.textInsetLeftMm - cell.textIndentMm)) {
      rowSpans.set(cell.row, [...(rowSpans.get(cell.row) ?? []), ...spans]);
    }
  }
  return {boundaries, layouts, hidden: getHiddenGridBoundaries(boundaries, rowSpans)};
}

function createPrintWindows(boundaries: readonly number[], columns: SpreadsheetPrintPreviewColumnViewModel[]) {
  const windows: {first: SpreadsheetPrintPreviewColumnViewModel; last: SpreadsheetPrintPreviewColumnViewModel}[] = [];
  for (const column of columns) {
    const previous = windows.at(-1);
    // Sheet adjacency ignores hidden/zero-width columns, not visible gaps.
    if (previous && boundaries[previous.last.index + 1] === boundaries[column.index]) previous.last = column;
    else windows.push({first: column, last: column});
  }
  return windows;
}

function projectPrintFills(boundaries: readonly number[], windows: ReturnType<typeof createPrintWindows>,
  rowPositions: ReadonlyMap<number, {top: number; height: number}>,
  fillRunsByRow: ReadonlyMap<number, readonly SpreadsheetPrintSheetReadModel["fillRuns"][number][]>) {
  const fills: SpreadsheetPrintPreviewPageViewModel["fills"] = [];
  for (const [rowIndex, row] of rowPositions) for (const run of fillRunsByRow.get(rowIndex) ?? []) {
    for (const [index, window] of windows.entries()) {
      const sheetLeft = boundaries[window.first.index]!, sheetRight = boundaries[window.last.index + 1]!;
      const left = Math.max(sheetLeft, boundaries[run.startCol]!), right = Math.min(sheetRight, boundaries[run.endCol + 1]!);
      if (right <= left) continue;
      fills.push({key: `${rowIndex}:${run.startCol}:${index}`, leftMm: left + window.first.leftMm - sheetLeft,
        topMm: row.top, widthMm: right - left, heightMm: row.height, backgroundColor: run.backgroundColor});
    }
  }
  return fills;
}

function projectPrintTexts(layout: ReturnType<typeof createSheetTextLayout>, windows: ReturnType<typeof createPrintWindows>,
  rowPositions: ReadonlyMap<number, {top: number; height: number}>) {
  const texts: SpreadsheetPrintPreviewTextViewModel[] = [];
  for (const {cell, spans} of layout.layouts) {
    const row = rowPositions.get(cell.row);
    if (!row) continue;
    for (const [index, window] of windows.entries()) {
      const sheetLeft = layout.boundaries[window.first.index]!, sheetRight = layout.boundaries[window.last.index + 1]!;
      if (!spans.some(span => span.left < sheetRight && span.right > sheetLeft)) continue;
      const left = Math.max(sheetLeft, cell.textClipLeftMm), right = Math.min(sheetRight, cell.textClipLeftMm + cell.textClipWidthMm);
      if (right <= left) continue;
      const shift = window.first.leftMm - sheetLeft;
      texts.push({key: `${cell.key}:text:${index}`, row: cell.row, col: cell.col, text: cell.text,
        ...(cell.segments ? {segments: cell.segments} : {}),
        ...(cell.fillLayout ? {fillLayout: shiftRepeatFillLayout(cell.fillLayout, shift), fill: cell.fill} : {}),
        topMm: row.top, heightMm: row.height, textColor: cell.textColor, fontFamily: cell.fontFamily, fontSizePt: cell.fontSizePt, lineHeightPt: cell.lineHeightPt,
        fontWeight: cell.fontWeight, fontStyle: cell.fontStyle, textDecoration: cell.textDecoration, verticalAlign: cell.verticalAlign,
        wrapStyle: cell.wrapStyle, paintTextAlign: cell.paintTextAlign, textPaddingMm: cell.textPaddingMm,
        textBoxLeftMm: cell.textBoxLeftMm + shift, textBoxWidthMm: cell.textBoxWidthMm,
        clipLeftMm: left + shift, clipWidthMm: right - left});
    }
  }
  return texts;
}

function createPrintGridlines(columns: SpreadsheetPrintPreviewColumnViewModel[], rows: SpreadsheetPrintPreviewRowViewModel[],
  contentLeft: number, contentTop: number, enabled: boolean, hidden: ReadonlyMap<number, ReadonlySet<number>>) {
  const gridlines: SpreadsheetPrintPreviewPageViewModel["gridlines"] = {vertical: [], horizontal: []};
  if (!enabled) return gridlines;
  const left = columns[0]?.leftMm ?? contentLeft, top = rows[0]?.topMm ?? contentTop;
  const lastColumn = columns.at(-1), lastRow = rows.at(-1);
  const right = lastColumn ? lastColumn.leftMm + lastColumn.widthMm : contentLeft;
  const bottom = lastRow ? lastRow.topMm + lastRow.heightMm : contentTop;
  const boundaries = [...columns.map(column => column.leftMm), right];
  boundaries.forEach((leftMm, boundaryIndex) => {
    let first = 0;
    const emit = (end: number) => {
      if (first < end) gridlines.vertical.push({key: `v:${boundaryIndex}:${first}`, leftMm,
        topMm: rows[first]!.topMm, heightMm: rows[end - 1]!.topMm + rows[end - 1]!.heightMm - rows[first]!.topMm});
    };
    for (let row = 0; row < rows.length; row++) {
      // The outer frame is always drawn.
      if (boundaryIndex > 0 && boundaryIndex < boundaries.length - 1 && hidden.get(rows[row]!.index)?.has(columns[boundaryIndex - 1]!.index + 1)) {
        emit(row); first = row + 1;
      }
    }
    emit(rows.length);
    if (rows.length === 0) gridlines.vertical.push({key: `v:${boundaryIndex}:0`, leftMm, topMm: top, heightMm: Math.max(0, bottom - top)});
  });
  gridlines.horizontal = [...rows.map(row => row.topMm), bottom].map((topMm, index) =>
    ({key: `h:${index}`, leftMm: left, topMm, widthMm: Math.max(0, right - left)}));
  return gridlines;
}

function partitionOwnsIndex(
  partition: PrintAxisPartition,
  partitionIndex: number,
  repeatItems: readonly PrintAxisItem[],
  index: number,
): boolean {
  return partition.items.some((item) => item.index === index)
    || (partitionIndex === 0 && repeatItems.some((item) => item.index === index));
}

function createPageSheetObjectViewModels(
  sheet: SpreadsheetPrintSheetReadModel,
  rowPage: PrintAxisPartition,
  rowPageIndex: number,
  columnPage: PrintAxisPartition,
  columnPageIndex: number,
  repeatRows: readonly PrintAxisItem[],
  repeatColumns: readonly PrintAxisItem[],
  rowPositions: ReadonlyMap<number, { top: number; height: number }>,
  columnPositions: ReadonlyMap<number, { left: number; width: number }>,
  scale: number,
  contentRect: { left: number; top: number; width: number; height: number },
): {
  objects: SpreadsheetPrintPreviewSheetObjectViewModel[];
  warnings: SpreadsheetPrintPreviewWarningViewModel[];
} {
  const objects: SpreadsheetPrintPreviewSheetObjectViewModel[] = [];
  const warnings: SpreadsheetPrintPreviewWarningViewModel[] = [];
  const contentRight = contentRect.left + contentRect.width;
  const contentBottom = contentRect.top + contentRect.height;

  for (const item of sheet.sheetObjects) {
    const object = item.object;
    if (!partitionOwnsIndex(
      rowPage,
      rowPageIndex,
      repeatRows,
      object.anchor.cell.row,
    ) || !partitionOwnsIndex(
      columnPage,
      columnPageIndex,
      repeatColumns,
      object.anchor.cell.col,
    )) continue;

    const row = rowPositions.get(object.anchor.cell.row);
    const column = columnPositions.get(object.anchor.cell.col);
    if (!row || !column) continue;
    const sourceLeftMm = column.left + (object.anchor.offsetX * scale * MM_PER_CSS_PIXEL);
    const sourceTopMm = row.top + (object.anchor.offsetY * scale * MM_PER_CSS_PIXEL);
    const sourceWidthMm = object.anchor.width * scale * MM_PER_CSS_PIXEL;
    const sourceHeightMm = object.anchor.height * scale * MM_PER_CSS_PIXEL;
    const leftMm = Math.max(contentRect.left, sourceLeftMm);
    const topMm = Math.max(contentRect.top, sourceTopMm);
    const rightMm = Math.min(contentRight, sourceLeftMm + sourceWidthMm);
    const bottomMm = Math.min(contentBottom, sourceTopMm + sourceHeightMm);
    if (rightMm <= leftMm || bottomMm <= topMm) continue;

    const clipped = leftMm > sourceLeftMm
      || topMm > sourceTopMm
      || rightMm < sourceLeftMm + sourceWidthMm
      || bottomMm < sourceTopMm + sourceHeightMm;
    const unsupportedKind = object.kind === "slicer"
      ? object.slicer.presentation === "timeline" ? "timeline" : "slicer"
      : undefined;
    const objectKind = unsupportedKind ?? object.kind;
    objects.push({
      id: object.id,
      name: object.name,
      kind: object.kind === "chart" || object.kind === "image"
        ? object.kind
        : "unsupported",
      ...(object.kind === "chart"
        ? {
            chartViewModel: createChartPointRenderViewModel({
              chart: object.chart,
              data: item.chartData ?? null,
              fallbackTitle: object.name,
            }),
          }
        : object.kind === "image"
          ? {
              imageDataUrl: `data:${object.image.contentType};base64,${object.image.data}`,
              imageDescription: object.image.description,
            }
          : { unsupportedKind }),
      leftMm,
      topMm,
      widthMm: rightMm - leftMm,
      heightMm: bottomMm - topMm,
      sourceOffsetLeftMm: leftMm - sourceLeftMm,
      sourceOffsetTopMm: topMm - sourceTopMm,
      sourceWidthMm,
      sourceHeightMm,
      clipped,
      zIndex: object.zIndex,
    });
    if (unsupportedKind) {
      warnings.push({
        key: `${sheet.sheetId}:${object.id}:unsupported`,
        kind: "unsupported-sheet-object",
        objectId: object.id,
        objectName: object.name,
        objectKind: unsupportedKind,
        sheetId: sheet.sheetId,
        sheetName: sheet.sheetName,
      });
    }
    if (clipped) {
      warnings.push({
        key: `${sheet.sheetId}:${object.id}:clipped`,
        kind: "clipped-sheet-object",
        objectId: object.id,
        objectName: object.name,
        objectKind,
        sheetId: sheet.sheetId,
        sheetName: sheet.sheetName,
      });
    }
  }

  return { objects, warnings };
}

function createSheetPages(sheet: SpreadsheetPrintSheetReadModel, charge: (kind: "pages" | "axisItems", count: number) => void, measure: SpreadsheetPrintPreviewContext["measureTextWidthPx"]) {
  const fillRunsByRow = new Map<number, SpreadsheetPrintSheetReadModel["fillRuns"][number][]>();
  for (const run of sheet.fillRuns) {
    if (sheet.hiddenRows[run.row] || sheet.filteredRows[run.row]) continue;
    const row = fillRunsByRow.get(run.row);
    if (row) row.push(run); else fillRunsByRow.set(run.row, [run]);
  }
  const paper = resolvePaper(sheet.settings);
  const requestedMargins = resolveMargins(sheet.settings, paper);
  const margins = {
    ...requestedMargins,
    top: hasHeaderFooterFields(sheet.settings.headerFooter?.header)
      ? Math.max(HEADER_FOOTER_MIN_MARGIN_MM, requestedMargins.top)
      : requestedMargins.top,
    bottom: hasHeaderFooterFields(sheet.settings.headerFooter?.footer)
      ? Math.max(HEADER_FOOTER_MIN_MARGIN_MM, requestedMargins.bottom)
      : requestedMargins.bottom,
  };
  const availableWidthMm = Math.max(10, paper.width - margins.left - margins.right);
  const availableHeightMm = Math.max(10, paper.height - margins.top - margins.bottom);
  const availableWidthPx = availableWidthMm / MM_PER_CSS_PIXEL;
  const availableHeightPx = availableHeightMm / MM_PER_CSS_PIXEL;
  const pages: PrintPreviewPageDraft[] = [];
  const headerFooterFields = createHeaderFooterFieldDrafts(
    sheet.settings,
    paper,
    margins,
  );

  sheet.regions.forEach((region, regionIndex) => {
    charge("axisItems", region.bottomRight.row - region.topLeft.row + 1 + region.bottomRight.col - region.topLeft.col + 1
      + (sheet.settings.repeatRows ? sheet.settings.repeatRows.end - sheet.settings.repeatRows.start + 1 : 0)
      + (sheet.settings.repeatColumns ? sheet.settings.repeatColumns.end - sheet.settings.repeatColumns.start + 1 : 0));
    const repeatColumns = sheet.settings.repeatColumns
      ? getAxisItems(
          sheet.settings.repeatColumns.start,
          sheet.settings.repeatColumns.end,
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
    const hiddenRows = { ...sheet.hiddenRows };
    for (const [row, hidden] of Object.entries(sheet.filteredRows)) {
      if (hidden) hiddenRows[Number(row)] = true;
    }
    const repeatRows = sheet.settings.repeatRows
      ? getAxisItems(
          sheet.settings.repeatRows.start,
          sheet.settings.repeatRows.end,
          sheet.rowHeights,
          hiddenRows,
          sheet.defaultRowHeight,
          false,
        )
      : [];
    const repeatRowIndices = new Set(repeatRows.map((row) => row.index));
    const rows = getAxisItems(
      region.topLeft.row,
      region.bottomRight.row,
      sheet.rowHeights,
      hiddenRows,
      sheet.defaultRowHeight,
    ).filter((row) => !repeatRowIndices.has(row.index));
    const headingWidth = sheet.settings.printHeadings ? ROW_HEADING_WIDTH_PX : 0;
    const headingHeight = sheet.settings.printHeadings ? COLUMN_HEADING_HEIGHT_PX : 0;
    const scale = resolveScale(
      sheet.settings,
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
      sheet.defaultRowHeight,
      availableHeightPx / scale - headingHeight - sumAxis(repeatRows),
    );
    const columnPages = partitionAxis(
      columns,
      columnCapacity,
      sheet.settings.manualColumnBreaks ?? [],
      getLeadingRepeatIndex(repeatColumns, columns),
    );
    const rowPages = partitionAxis(
      rows,
      rowCapacity,
      sheet.settings.manualRowBreaks ?? [],
      getLeadingRepeatIndex(repeatRows, rows),
    );

    charge("pages", rowPages.length * columnPages.length);
    const textLayout = createSheetTextLayout(sheet, region, scale, measure);
    const mergedTextLayouts = createMergedTextLayouts(sheet, hiddenRows, scale, measure);
    for (const [rowPageIndex, rowPage] of rowPages.entries()) {
      for (const [columnPageIndex, columnPage] of columnPages.entries()) {
        const pageRows = [...repeatRows, ...rowPage.items];
        const pageColumns = [...repeatColumns, ...columnPage.items];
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
        const cells = createPageCellViewModels(sheet, pageRows, pageColumns, rowPositions, columnPositions,
          hiddenRows, scale, fillRunsByRow, mergedTextLayouts).map(projectCell);
        const windows = createPrintWindows(textLayout.boundaries, columnViewModels);
        const texts = projectPrintTexts(textLayout, windows, rowPositions);
        const fills = projectPrintFills(textLayout.boundaries, windows, rowPositions, fillRunsByRow);
        const borders = createBorderViewModels(
          sheet,
          rowPositions,
          columnPositions,
          hiddenRows,
          scale,
        );
        const sheetObjects = createPageSheetObjectViewModels(
          sheet,
          rowPage,
          rowPageIndex,
          columnPage,
          columnPageIndex,
          repeatRows,
          repeatColumns,
          rowPositions,
          columnPositions,
          scale,
          {
            left: margins.left,
            top: margins.top,
            width: availableWidthMm,
            height: availableHeightMm,
          },
        );

        pages.push({
          key: `${sheet.sheetId}:${regionIndex}:${rowPageIndex}:${columnPageIndex}`,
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
          gridlines: createPrintGridlines(columnViewModels, rowViewModels, margins.left, margins.top, sheet.settings.printGridlines, textLayout.hidden),
          printHeadings: sheet.settings.printHeadings,
          manualRowBreakBefore: rowPage.manualBreakBefore,
          manualColumnBreakBefore: columnPage.manualBreakBefore,
          headerFooterFields,
          borders,
          columns: columnViewModels,
          rows: rowViewModels,
          cells,
          fills,
          texts,
          sheetObjects: sheetObjects.objects,
          warnings: sheetObjects.warnings,
        });
      }
    }
  });
  return pages;
}

export function createSpreadsheetPrintPreviewViewModel(
  readModel: SpreadsheetPrintReadModel,
  context: SpreadsheetPrintPreviewContext,
): SpreadsheetPrintPreviewViewModel {
  for (const value of [context.maxPages, context.maxAxisItems])
    if (value !== undefined && (!Number.isSafeInteger(value) || value < 1)) throw new RangeError("Print preview limits must be positive integers.");
  const remaining = {pages: context.maxPages ?? Infinity, axisItems: context.maxAxisItems ?? Infinity};
  const charge = (kind: "pages" | "axisItems", count: number) => {
    remaining[kind] -= count;
    if (remaining[kind] < 0) throw new RangeError(`Print preview exceeds its ${kind === "pages" ? "page" : "row/column"} limit. Choose a smaller print area.`);
  };
  const pages = readModel.sheets.flatMap(sheet => createSheetPages(sheet, charge, context.measureTextWidthPx));
  const resolvedContext = {
    workbookName: context.workbookName ?? "",
    now: context.now ?? new Date(),
    locale: context.locale ?? "en-US",
    ...(context.timeZone ? { timeZone: context.timeZone } : {}),
  };
  const finalizedPages = pages.map((draft, index) => {
      const { headerFooterFields, ...page } = draft;
      const pageNumber = index + 1;
      const pageCount = pages.length;
      return {
        ...page,
        pageNumber,
        pageCount,
        headerFooterItems: headerFooterFields.map((item) => ({
          key: `${item.location}:${item.alignment}`,
          location: item.location,
          alignment: item.alignment,
          text: resolveHeaderFooterFieldText(
            item.field,
            { pageNumber, pageCount, sheetName: page.sheetName },
            resolvedContext,
          ),
          leftMm: item.leftMm,
          topMm: item.topMm,
          widthMm: item.widthMm,
          heightMm: item.heightMm,
        })),
      };
    });
  return {
    pageCount: finalizedPages.length,
    pages: finalizedPages,
    warnings: finalizedPages.flatMap((page) => page.warnings),
  };
}

type SpreadsheetPrintCellReadModel = Immutable<MutableSpreadsheetPrintCellReadModel>;

type SpreadsheetPrintReadModel = Immutable<MutableSpreadsheetPrintReadModel>;

type SpreadsheetPrintSheetReadModel = Immutable<MutableSpreadsheetPrintSheetReadModel>;
