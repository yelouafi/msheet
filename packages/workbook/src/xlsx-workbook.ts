import type ExcelJS from "exceljs";
import type {
  Border as ExcelBorder,
  Cell as ExcelCell,
  CellErrorValue as ExcelCellErrorValue,
  CellFormulaValue as ExcelCellFormulaValue,
  Color as ExcelColor,
  Fill as ExcelFill,
  PageSetup as ExcelPageSetup,
  Worksheet as ExcelWorksheet,
} from "exceljs";
import type JSZip from "jszip";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  getCellBorderStyle,
  getOwnerCellForBorderEdge,
  parseBorderEdgeKey,
  type BorderSide,
} from "@msheet/core/borders";
import { cellKey, parseKey } from "@msheet/core/cell-address";
import { isError } from "@msheet/core/errors";
import { numericToApproxNumber } from "@msheet/core/numeric";
import {
  DEFAULT_COLS,
  DEFAULT_ROW_HEIGHT,
  DEFAULT_ROWS,
} from "@msheet/core/spreadsheet-defaults";
import type {
  BorderLineStyle,
  BorderStyle,
  CellData,
  CellFormat,
  CellSource,
  MergeRegion,
  Worksheet,
} from "@msheet/core/types";
import { inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import type { PersistedState } from "./SpreadsheetEngine";
import { DEFAULT_WORKSHEET_PRINT_SETTINGS } from "./print-settings";

export const XLSX_WORKBOOK_EXTENSION = ".xlsx";
export const XLSX_WORKBOOK_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const MAX_XLSX_COMPRESSED_BYTES = 50 * 1024 * 1024;
const MAX_XLSX_UNCOMPRESSED_BYTES = 250 * 1024 * 1024;
const MAX_XLSX_ARCHIVE_ENTRIES = 10_000;
const EXCEL_COLUMN_CHARACTER_PIXELS = 7;
const EXCEL_COLUMN_PADDING_PIXELS = 5;
const POINTS_TO_PIXELS = 96 / 72;

export type XlsxWorkbookFormatErrorCode =
  | "empty-workbook"
  | "file-too-large"
  | "invalid-file";

export class XlsxWorkbookFormatError extends Error {
  constructor(
    public readonly code: XlsxWorkbookFormatErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "XlsxWorkbookFormatError";
  }
}

export type XlsxCompatibilityWarningCode =
  | "charts"
  | "conditional-formats"
  | "custom-colors"
  | "data-validation"
  | "dimensions-approximated"
  | "external-links"
  | "formula-result"
  | "hyperlinks"
  | "macros"
  | "named-ranges"
  | "notes"
  | "pivot-tables"
  | "print-settings"
  | "rich-text"
  | "sheet-objects"
  | "sheet-visibility"
  | "tables-and-filters"
  | "unsupported-cell-style"
  | "unsupported-content"
  | "worksheet-groups";

export interface XlsxCompatibilityWarning {
  code: XlsxCompatibilityWarningCode;
  message: string;
  sheetName?: string;
}

export interface ParsedXlsxWorkbook {
  state: PersistedState;
  warnings: XlsxCompatibilityWarning[];
}

export interface SerializedXlsxWorkbook {
  bytes: Uint8Array;
  warnings: XlsxCompatibilityWarning[];
}

class WarningCollector {
  private readonly warningsByKey = new Map<string, XlsxCompatibilityWarning>();

  add(
    code: XlsxCompatibilityWarningCode,
    message: string,
    sheetName?: string,
  ): void {
    const key = `${code}:${sheetName ?? "workbook"}`;
    if (this.warningsByKey.has(key)) return;
    this.warningsByKey.set(key, {
      code,
      message,
      ...(sheetName ? { sheetName } : {}),
    });
  }

  toArray(): XlsxCompatibilityWarning[] {
    return [...this.warningsByKey.values()];
  }
}

async function createExcelWorkbook(): Promise<ExcelJS.Workbook> {
  const module = await import("exceljs");
  return new module.default.Workbook();
}

function asUint8Array(bytes: ArrayBuffer | Uint8Array): Uint8Array {
  return bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
}

function getArchiveUncompressedSize(entry: JSZip.JSZipObject): number {
  const internal = entry as JSZip.JSZipObject & {
    _data?: { uncompressedSize?: unknown };
  };
  const size = internal._data?.uncompressedSize;
  return typeof size === "number" && Number.isFinite(size) ? size : 0;
}

async function inspectXlsxArchive(
  bytes: Uint8Array,
  warnings: WarningCollector,
): Promise<void> {
  if (bytes.byteLength === 0) {
    throw new XlsxWorkbookFormatError("invalid-file", "The XLSX file is empty.");
  }
  if (bytes.byteLength > MAX_XLSX_COMPRESSED_BYTES) {
    throw new XlsxWorkbookFormatError(
      "file-too-large",
      "The XLSX file exceeds the supported compressed size limit.",
    );
  }

  let archive: JSZip;
  try {
    const module = await import("jszip");
    archive = await module.default.loadAsync(bytes);
  } catch {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      "The file is not a valid XLSX archive.",
    );
  }

  const entries = Object.values(archive.files).filter((entry) => !entry.dir);
  if (
    entries.length > MAX_XLSX_ARCHIVE_ENTRIES
    || entries.reduce((sum, entry) => sum + getArchiveUncompressedSize(entry), 0)
      > MAX_XLSX_UNCOMPRESSED_BYTES
  ) {
    throw new XlsxWorkbookFormatError(
      "file-too-large",
      "The expanded XLSX workbook exceeds the supported safety limit.",
    );
  }
  if (!archive.file("[Content_Types].xml") || !archive.file("xl/workbook.xml")) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      "The archive does not contain a valid XLSX workbook.",
    );
  }

  const names = entries.map((entry) => entry.name.toLowerCase());
  if (names.some((name) => name.startsWith("xl/charts/"))) {
    warnings.add("charts", "Charts are not imported in this XLSX baseline.");
  }
  if (names.some((name) => name.startsWith("xl/pivottables/") || name.startsWith("xl/pivotcache/"))) {
    warnings.add("pivot-tables", "PivotTables are not imported in this XLSX baseline.");
  }
  if (names.some((name) => name.includes("slicer"))) {
    warnings.add("sheet-objects", "Slicers and timelines are not imported from XLSX files.");
  }
  if (names.some((name) => name === "xl/vbaproject.bin")) {
    warnings.add("macros", "Macros are not imported and will not be present in later exports.");
  }
  if (names.some((name) => name.startsWith("xl/externallinks/"))) {
    warnings.add("external-links", "External workbook links are not imported.");
  }
  if (names.some((name) => name.startsWith("customxml/"))) {
    warnings.add("unsupported-content", "Custom XML parts are not imported.");
  }
}

function excelColumnWidthToPixels(width: number): number {
  return Math.max(1, Math.round(width * EXCEL_COLUMN_CHARACTER_PIXELS + EXCEL_COLUMN_PADDING_PIXELS));
}

function pixelsToExcelColumnWidth(width: number): number {
  return Math.max(1, (width - EXCEL_COLUMN_PADDING_PIXELS) / EXCEL_COLUMN_CHARACTER_PIXELS);
}

function excelRowHeightToPixels(height: number): number {
  return Math.max(1, Math.round(height * POINTS_TO_PIXELS));
}

function pixelsToExcelRowHeight(height: number): number {
  return Math.max(1, height / POINTS_TO_PIXELS);
}

function readExcelColor(
  color: Partial<ExcelColor> | undefined,
  warnings: WarningCollector,
  sheetName: string,
): string | undefined {
  const argb = color?.argb?.trim();
  if (argb && /^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(argb)) {
    return `#${argb.slice(-6).toLowerCase()}`;
  }
  if (color && Object.keys(color).length > 0) {
    warnings.add(
      "unsupported-cell-style",
      "Theme-based or indexed colors are approximated with msheet defaults.",
      sheetName,
    );
  }
  return undefined;
}

function toExcelColor(color: string): Partial<ExcelColor> | undefined {
  const match = color.trim().match(/^#?([0-9a-f]{6})$/i);
  return match ? { argb: `FF${match[1].toUpperCase()}` } : undefined;
}

function importCellFormat(
  cell: ExcelCell,
  warnings: WarningCollector,
  sheetName: string,
): CellFormat | undefined {
  const format: CellFormat = {};
  const font = cell.font;
  if (font?.bold) format.bold = true;
  if (font?.italic) format.italic = true;
  if (font?.strike) format.strikethrough = true;
  if (font?.underline && font.underline !== "none") format.underline = true;
  if (font?.name) format.fontFamily = font.name;
  if (typeof font?.size === "number") format.fontSize = font.size;
  const textColor = readExcelColor(font?.color, warnings, sheetName);
  if (textColor) format.textColor = textColor;

  const fill = cell.fill as ExcelFill | undefined;
  if (fill?.type === "pattern" && fill.pattern === "solid") {
    const bgColor = readExcelColor(fill.fgColor, warnings, sheetName);
    if (bgColor) format.bgColor = bgColor;
  } else if (fill && !(fill.type === "pattern" && fill.pattern === "none")) {
    warnings.add(
      "unsupported-cell-style",
      "Gradient and patterned fills are not preserved.",
      sheetName,
    );
  }

  const alignment = cell.alignment;
  if (alignment?.horizontal === "left" || alignment?.horizontal === "center" || alignment?.horizontal === "right") {
    format.align = alignment.horizontal;
  } else if (alignment?.horizontal) {
    warnings.add(
      "unsupported-cell-style",
      "Special horizontal alignment modes are approximated.",
      sheetName,
    );
  }
  if (alignment?.vertical === "top" || alignment?.vertical === "middle" || alignment?.vertical === "bottom") {
    format.verticalAlign = alignment.vertical;
  }
  if (alignment?.wrapText) format.wrapStyle = "wrap";
  if (typeof alignment?.indent === "number" && alignment.indent > 0) {
    format.indent = alignment.indent;
  }
  if (alignment?.textRotation || alignment?.shrinkToFit) {
    warnings.add(
      "unsupported-cell-style",
      "Text rotation and shrink-to-fit are not preserved.",
      sheetName,
    );
  }

  if (cell.numFmt && cell.numFmt !== "General") format.displayFormat = cell.numFmt;
  return Object.keys(format).length > 0 ? format : undefined;
}

function exportCellFormat(
  cell: ExcelCell,
  format: CellFormat | undefined,
  warnings: WarningCollector,
  sheetName: string,
): void {
  if (!format) return;

  if (
    format.bold !== undefined
    || format.italic !== undefined
    || format.underline !== undefined
    || format.strikethrough !== undefined
    || format.fontFamily
    || format.fontSize !== undefined
    || format.textColor
  ) {
    cell.font = {
      ...(format.bold !== undefined ? { bold: format.bold } : {}),
      ...(format.italic !== undefined ? { italic: format.italic } : {}),
      ...(format.underline !== undefined ? { underline: format.underline } : {}),
      ...(format.strikethrough !== undefined ? { strike: format.strikethrough } : {}),
      ...(format.fontFamily ? { name: format.fontFamily } : {}),
      ...(format.fontSize !== undefined ? { size: format.fontSize } : {}),
      ...(format.textColor && toExcelColor(format.textColor)
        ? { color: toExcelColor(format.textColor) }
        : {}),
    };
  }
  const fillColor = format.bgColor ? toExcelColor(format.bgColor) : undefined;
  if (fillColor) {
    cell.fill = { type: "pattern", pattern: "solid", fgColor: fillColor };
  }
  if (
    format.align
    || format.verticalAlign
    || format.wrapStyle
    || format.indent !== undefined
  ) {
    cell.alignment = {
      ...(format.align ? { horizontal: format.align } : {}),
      ...(format.verticalAlign ? { vertical: format.verticalAlign } : {}),
      ...(format.wrapStyle ? { wrapText: format.wrapStyle === "wrap" } : {}),
      ...(format.indent !== undefined ? { indent: format.indent } : {}),
    };
  }
  if (format.wrapStyle === "clip") {
    warnings.add(
      "unsupported-cell-style",
      "Clip text behavior is exported as ordinary unwrapped text.",
      sheetName,
    );
  }
  if (format.displayFormat) cell.numFmt = format.displayFormat;
  if (format.dataBar) {
    warnings.add(
      "conditional-formats",
      "Resolved data-bar presentation is not exported as an XLSX conditional format.",
      sheetName,
    );
  }
}

function excelBorderStyleToMsheet(style: ExcelBorder["style"]): {
  lineStyle: BorderLineStyle;
  width: number;
} {
  if (style === "dotted" || style === "hair") return { lineStyle: "dotted", width: 1 };
  if (style === "dashed" || style === "mediumDashed") return { lineStyle: "dashed", width: style === "mediumDashed" ? 2 : 1 };
  if (style === "double") return { lineStyle: "double", width: 2 };
  return {
    lineStyle: "solid",
    width: style === "medium" || style === "mediumDashDot" || style === "mediumDashDotDot"
      ? 2
      : style === "thick"
        ? 3
        : 1,
  };
}

function importBorder(
  sheet: Worksheet,
  row: number,
  col: number,
  side: BorderSide,
  border: Partial<ExcelBorder> | undefined,
  order: number,
  warnings: WarningCollector,
): void {
  if (!border?.style) return;
  const ref = getCellBorderEdgeRef(row, col, side);
  const key = createBorderEdgeKey(ref.axis, ref.line, ref.offset);
  const owner = getBorderEdgeOwnerForSide(side);
  const color = readExcelColor(border.color, warnings, sheet.name) ?? "#111827";
  const style = excelBorderStyleToMsheet(border.style);
  const edge = sheet.borderEdges[key] ?? {};
  edge[owner] = {
    order,
    style: { color, ...style },
  };
  sheet.borderEdges[key] = edge;
}

function msheetBorderStyleToExcel(style: BorderStyle): Partial<ExcelBorder> {
  const excelStyle = style.lineStyle === "dotted"
    ? "dotted"
    : style.lineStyle === "dashed"
      ? (style.width >= 2 ? "mediumDashed" : "dashed")
      : style.lineStyle === "double"
        ? "double"
        : style.width >= 3
          ? "thick"
          : style.width >= 2
            ? "medium"
            : "thin";
  return {
    style: excelStyle,
    ...(toExcelColor(style.color) ? { color: toExcelColor(style.color) } : {}),
  };
}

function exportCellBorders(cell: ExcelCell, sheet: Worksheet, row: number, col: number): void {
  const top = getCellBorderStyle(sheet.borderEdges, row, col, "top");
  const right = getCellBorderStyle(sheet.borderEdges, row, col, "right");
  const bottom = getCellBorderStyle(sheet.borderEdges, row, col, "bottom");
  const left = getCellBorderStyle(sheet.borderEdges, row, col, "left");
  if (!top && !right && !bottom && !left) return;
  cell.border = {
    ...(top ? { top: msheetBorderStyleToExcel(top) } : {}),
    ...(right ? { right: msheetBorderStyleToExcel(right) } : {}),
    ...(bottom ? { bottom: msheetBorderStyleToExcel(bottom) } : {}),
    ...(left ? { left: msheetBorderStyleToExcel(left) } : {}),
  };
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

function hasExcelError(value: unknown): value is { error: string } {
  return isRecord(value) && typeof value.error === "string";
}

function hasExcelRichText(value: unknown): value is { richText: Array<{ text?: unknown }> } {
  return isRecord(value) && Array.isArray(value.richText);
}

function hasExcelHyperlink(value: unknown): value is { hyperlink: string; text?: unknown } {
  return isRecord(value) && typeof value.hyperlink === "string";
}

function countFractionDigits(value: number): number {
  const text = Math.abs(value).toString().toLowerCase();
  if (text.includes("e-")) {
    const [mantissa, exponentText] = text.split("e-");
    const exponent = Number(exponentText);
    return Math.min(15, exponent + (mantissa.split(".")[1]?.length ?? 0));
  }
  return Math.min(15, text.split(".")[1]?.length ?? 0);
}

function isPercentFormat(format: string | undefined): boolean {
  return !!format && /(^|[^\\])%/.test(format);
}

function dateToSerial(date: Date): number {
  return (date.getTime() - Date.UTC(1899, 11, 30)) / (24 * 60 * 60 * 1000);
}

function importCellData(
  cell: ExcelCell,
  warnings: WarningCollector,
  sheetName: string,
): CellData | null {
  const format = importCellFormat(cell, warnings, sheetName);
  if (cell.note) warnings.add("notes", "Cell notes are flattened to cell content only when needed.", sheetName);

  if (cell.formula) {
    return {
      input: `=${cell.formula}`,
      value: null,
      source: { kind: "formula" },
      ...(format ? { format } : {}),
    };
  }

  const value = cell.value;
  if (value === null || value === undefined) {
    return format ? { input: "", value: null, format } : null;
  }
  if (typeof value === "number") {
    const isPercent = isPercentFormat(format?.displayFormat);
    return {
      input: String(value),
      value: { kind: "number", value },
      source: {
        kind: "number",
        fractionDigits: countFractionDigits(isPercent ? value * 100 : value),
        isPercent,
      },
      ...(format ? { format } : {}),
    };
  }
  if (typeof value === "string") {
    return {
      input: value,
      value,
      source: { kind: "text" },
      ...(format ? { format } : {}),
    };
  }
  if (typeof value === "boolean") {
    return {
      input: value ? "TRUE" : "FALSE",
      value,
      source: { kind: "boolean" },
      ...(format ? { format } : {}),
    };
  }
  if (value instanceof Date) {
    const serial = dateToSerial(value);
    const temporalKind = inferTemporalInputKindFromDisplayFormat(
      format?.displayFormat,
      serial,
    ) ?? "date";
    return {
      input: value.toISOString(),
      value: { kind: "number", value: serial },
      source: { kind: "temporal", temporalKind },
      ...(format ? { format } : {}),
    };
  }
  if (hasExcelHyperlink(value)) {
    const text = typeof value.text === "string" ? value.text : value.hyperlink;
    warnings.add("hyperlinks", "Hyperlinks are imported as plain display text.", sheetName);
    return {
      input: text,
      value: text,
      source: { kind: "text" },
      ...(format ? { format } : {}),
    };
  }
  if (hasExcelRichText(value)) {
    const text = value.richText.map((part) => (
      typeof part.text === "string" ? part.text : ""
    )).join("");
    warnings.add("rich-text", "Rich text is imported as plain text.", sheetName);
    return {
      input: text,
      value: text,
      source: { kind: "text" },
      ...(format ? { format } : {}),
    };
  }
  if (hasExcelError(value)) {
    warnings.add("formula-result", "Literal Excel error cells are imported as text.", sheetName);
    return {
      input: value.error,
      value: value.error,
      source: { kind: "text" },
      ...(format ? { format } : {}),
    };
  }

  warnings.add("unsupported-content", "An unsupported cell value was converted to text.", sheetName);
  const text = cell.text;
  return {
    input: text,
    value: text,
    source: { kind: "text" },
    ...(format ? { format } : {}),
  };
}

function parseA1Cell(reference: string): { row: number; col: number } | null {
  const match = reference.replace(/\$/g, "").match(/^([A-Z]+)(\d+)$/i);
  if (!match) return null;
  let col = 0;
  for (const character of match[1].toUpperCase()) {
    col = col * 26 + character.charCodeAt(0) - 64;
  }
  return { row: Number(match[2]) - 1, col: col - 1 };
}

function parseMergeRange(reference: string): MergeRegion | null {
  const [startText, endText] = reference.split(":");
  if (!startText || !endText) return null;
  const start = parseA1Cell(startText);
  const end = parseA1Cell(endText);
  return start && end ? { start, end } : null;
}

function hasModelEntries(value: unknown): boolean {
  return isRecord(value) && Object.keys(value).length > 0;
}

function hasNonDefaultExcelPageSetup(pageSetup: Partial<ExcelPageSetup> | null | undefined): boolean {
  if (!pageSetup) return false;
  const margins = pageSetup.margins;
  const hasCustomMargins = !!margins && (
    margins.left !== 0.7
    || margins.right !== 0.7
    || margins.top !== 0.75
    || margins.bottom !== 0.75
    || margins.header !== 0.3
    || margins.footer !== 0.3
  );
  return hasCustomMargins
    || (pageSetup.orientation !== undefined && pageSetup.orientation !== "portrait")
    || pageSetup.paperSize !== undefined
    || pageSetup.fitToPage === true
    || (pageSetup.scale !== undefined && pageSetup.scale !== 100)
    || (pageSetup.fitToWidth !== undefined && pageSetup.fitToWidth !== 1)
    || (pageSetup.fitToHeight !== undefined && pageSetup.fitToHeight !== 1)
    || (pageSetup.pageOrder !== undefined && pageSetup.pageOrder !== "downThenOver")
    || pageSetup.blackAndWhite === true
    || pageSetup.draft === true
    || (pageSetup.cellComments !== undefined && pageSetup.cellComments !== "None")
    || (pageSetup.errors !== undefined && pageSetup.errors !== "displayed")
    || pageSetup.showGridLines === true
    || pageSetup.showRowColHeaders === true
    || pageSetup.horizontalCentered === true
    || pageSetup.verticalCentered === true
    || !!pageSetup.printArea
    || !!pageSetup.printTitlesRow
    || !!pageSetup.printTitlesColumn;
}

function inspectWorksheetFeatures(
  worksheet: ExcelWorksheet,
  warnings: WarningCollector,
): void {
  if (worksheet.state !== "visible") {
    warnings.add("sheet-visibility", "Hidden worksheet state is not imported.", worksheet.name);
  }
  if (worksheet.autoFilter || worksheet.getTables().length > 0) {
    warnings.add("tables-and-filters", "Excel tables and filters are not imported yet.", worksheet.name);
  }
  if (worksheet.getImages().length > 0 || worksheet.getBackgroundImageId()) {
    warnings.add("sheet-objects", "Worksheet images are not imported.", worksheet.name);
  }
  const internals = worksheet as ExcelWorksheet & {
    conditionalFormattings?: unknown[];
    dataValidations?: { model?: unknown };
    sheetProtection?: unknown;
  };
  if ((internals.conditionalFormattings?.length ?? 0) > 0) {
    warnings.add("conditional-formats", "Conditional formats are not imported yet.", worksheet.name);
  }
  if (hasModelEntries(internals.dataValidations?.model)) {
    warnings.add("data-validation", "Data validation is not imported yet.", worksheet.name);
  }
  if (internals.sheetProtection) {
    warnings.add("unsupported-content", "Worksheet protection is not imported.", worksheet.name);
  }
  if (worksheet.columns.some((column) => (column.outlineLevel ?? 0) > 0)) {
    warnings.add("worksheet-groups", "Column groups are not imported.", worksheet.name);
  }
  let hasRowGroups = false;
  worksheet.eachRow((row) => {
    if ((row.outlineLevel ?? 0) > 0) hasRowGroups = true;
  });
  if (hasRowGroups) {
    warnings.add("worksheet-groups", "Row groups are not imported.", worksheet.name);
  }

  const nonEmptyHeaderFooterKeys = Object.entries(worksheet.headerFooter ?? {}).filter(([, value]) => (
    value !== undefined && value !== null && value !== false && value !== ""
  ));
  if (hasNonDefaultExcelPageSetup(worksheet.pageSetup) || nonEmptyHeaderFooterKeys.length > 0) {
    warnings.add("print-settings", "XLSX print settings are not imported in this increment.", worksheet.name);
  }
}

function importWorksheet(
  worksheet: ExcelWorksheet,
  sheetId: string,
  warnings: WarningCollector,
): Worksheet {
  inspectWorksheetFeatures(worksheet, warnings);
  const sheet: Worksheet = {
    id: sheetId,
    name: worksheet.name,
    cells: {},
    borderEdges: {},
    merges: {},
    columnWidths: {},
    rowHeights: {},
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    frozenRows: 0,
    frozenColumns: 0,
  };

  worksheet.columns.forEach((column, index) => {
    if (column.isCustomWidth && typeof column.width === "number") {
      sheet.columnWidths[index] = excelColumnWidthToPixels(column.width);
      warnings.add(
        "dimensions-approximated",
        "Excel column widths and row heights are converted approximately.",
        worksheet.name,
      );
    }
    if (column.hidden) sheet.hiddenColumns![index] = true;
  });

  let borderOrder = 1;
  worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    const zeroRow = rowNumber - 1;
    if (typeof row.height === "number") {
      sheet.rowHeights[zeroRow] = excelRowHeightToPixels(row.height);
      warnings.add(
        "dimensions-approximated",
        "Excel column widths and row heights are converted approximately.",
        worksheet.name,
      );
    }
    if (row.hidden) sheet.hiddenRows![zeroRow] = true;

    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const zeroCol = colNumber - 1;
      if (cell.isMerged && cell.master.address !== cell.address) return;
      const data = importCellData(cell, warnings, worksheet.name);
      if (data) sheet.cells[cellKey(zeroRow, zeroCol)] = data;
      importBorder(sheet, zeroRow, zeroCol, "top", cell.border?.top, borderOrder++, warnings);
      importBorder(sheet, zeroRow, zeroCol, "right", cell.border?.right, borderOrder++, warnings);
      importBorder(sheet, zeroRow, zeroCol, "bottom", cell.border?.bottom, borderOrder++, warnings);
      importBorder(sheet, zeroRow, zeroCol, "left", cell.border?.left, borderOrder++, warnings);
      if (cell.border?.diagonal?.style) {
        warnings.add("unsupported-cell-style", "Diagonal borders are not imported.", worksheet.name);
      }
    });
  });

  for (const reference of worksheet.model.merges ?? []) {
    const merge = parseMergeRange(reference);
    if (merge) sheet.merges[cellKey(merge.start.row, merge.start.col)] = merge;
  }

  const views = worksheet.views ?? [];
  const frozenView = views.find((view) => view.state === "frozen");
  if (frozenView?.state === "frozen") {
    sheet.frozenRows = Math.max(0, Math.floor(frozenView.ySplit ?? 0));
    sheet.frozenColumns = Math.max(0, Math.floor(frozenView.xSplit ?? 0));
  }
  if (views.some((view) => view.state === "split")) {
    warnings.add("unsupported-content", "Split panes are not imported.", worksheet.name);
  }
  return sheet;
}

export async function parseXlsxWorkbook(
  input: ArrayBuffer | Uint8Array,
): Promise<ParsedXlsxWorkbook> {
  const bytes = asUint8Array(input);
  const warnings = new WarningCollector();
  await inspectXlsxArchive(bytes, warnings);

  const workbook = await createExcelWorkbook();
  try {
    await workbook.xlsx.load(bytes as never);
  } catch {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      "The XLSX workbook could not be parsed.",
    );
  }
  if (workbook.worksheets.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "The XLSX workbook does not contain any worksheets.",
    );
  }
  if ((workbook.definedNames.model?.length ?? 0) > 0) {
    warnings.add("named-ranges", "Workbook and worksheet names are not imported yet.");
  }

  const sheets: Record<string, Worksheet> = {};
  const sheetOrder: string[] = [];
  let rows = DEFAULT_ROWS;
  let cols = DEFAULT_COLS;
  workbook.worksheets.forEach((worksheet, index) => {
    const sheetId = `sheet-${index + 1}`;
    const sheet = importWorksheet(worksheet, sheetId, warnings);
    sheets[sheetId] = sheet;
    sheetOrder.push(sheetId);
    rows = Math.max(rows, worksheet.rowCount);
    cols = Math.max(cols, worksheet.columnCount);
  });

  return {
    state: {
      sheets,
      sheetOrder,
      config: { rows, cols },
      namedRanges: {},
      tables: {},
      pivotSources: {},
      pivotTables: {},
      sheetObjects: {},
      customColors: [],
    },
    warnings: warnings.toArray(),
  };
}

function toExcelErrorValue(value: string): ExcelCellErrorValue["error"] {
  switch (value) {
    case "#REF!":
    case "#DIV/0!":
    case "#NUM!":
    case "#VALUE!":
    case "#N/A":
    case "#NAME?":
    case "#NULL!":
      return value;
    default:
      return "#VALUE!";
  }
}

function toExcelCellValue(cell: CellData): ExcelJS.CellValue {
  if (cell.source?.kind === "formula" || cell.input.trimStart().startsWith("=")) {
    const result = isError(cell.value)
      ? { error: toExcelErrorValue(cell.value.type) }
      : cell.value && typeof cell.value === "object" && "kind" in cell.value
        ? numericToApproxNumber(cell.value)
        : cell.value;
    return {
      formula: cell.input.trimStart().slice(1),
      ...(result !== null && result !== undefined ? { result } : {}),
    } satisfies ExcelCellFormulaValue;
  }
  if (cell.value && typeof cell.value === "object" && "kind" in cell.value) {
    return numericToApproxNumber(cell.value);
  }
  if (isError(cell.value)) return { error: toExcelErrorValue(cell.value.type) };
  return cell.value;
}

function getDefaultTemporalFormat(source: CellSource | undefined): string | undefined {
  if (source?.kind !== "temporal") return undefined;
  if (source.temporalKind === "time") return "h:mm:ss";
  if (source.temporalKind === "date-time") return "m/d/yyyy h:mm:ss";
  return "m/d/yyyy";
}

function collectCellsWithBorders(sheet: Worksheet): Set<string> {
  const keys = new Set(Object.keys(sheet.cells));
  for (const key of Object.keys(sheet.borderEdges)) {
    const ref = parseBorderEdgeKey(key);
    if (!ref) continue;
    for (const owner of ["start", "end"] as const) {
      const coord = getOwnerCellForBorderEdge(ref, owner);
      if (coord && coord.row >= 0 && coord.col >= 0) keys.add(cellKey(coord.row, coord.col));
    }
  }
  return keys;
}

function addExportWarnings(state: PersistedState, warnings: WarningCollector): void {
  if (Object.keys(state.namedRanges ?? {}).length > 0) {
    warnings.add("named-ranges", "Named ranges are not exported in this XLSX increment.");
  }
  if (Object.keys(state.tables ?? {}).length > 0) {
    warnings.add("tables-and-filters", "Tables are exported as ordinary cells without table semantics.");
  }
  if (Object.keys(state.pivotTables ?? {}).length > 0 || Object.keys(state.pivotSources ?? {}).length > 0) {
    warnings.add("pivot-tables", "PivotTables are exported as their materialized cells only.");
  }
  if (Object.keys(state.sheetObjects ?? {}).length > 0) {
    warnings.add("sheet-objects", "Charts and other sheet objects are not exported yet.");
  }
  if ((state.customColors?.length ?? 0) > 0) {
    warnings.add("custom-colors", "The msheet custom-color palette is not exported.");
  }
  for (const sheet of Object.values(state.sheets)) {
    if (sheet.filters || Object.values(state.tables ?? {}).some((table) => table.sheetId === sheet.id)) {
      warnings.add("tables-and-filters", "Filters are exported as the current visible row state only.", sheet.name);
    }
    if ((sheet.conditionalFormats?.length ?? 0) > 0) {
      warnings.add("conditional-formats", "Conditional-format rules are not exported yet.", sheet.name);
    }
    if (sheet.printSettings && (
      sheet.printSettings.orientation !== DEFAULT_WORKSHEET_PRINT_SETTINGS.orientation
      || JSON.stringify(sheet.printSettings.paperSize) !== JSON.stringify(DEFAULT_WORKSHEET_PRINT_SETTINGS.paperSize)
      || JSON.stringify(sheet.printSettings.margins) !== JSON.stringify(DEFAULT_WORKSHEET_PRINT_SETTINGS.margins)
      || JSON.stringify(sheet.printSettings.scaling) !== JSON.stringify(DEFAULT_WORKSHEET_PRINT_SETTINGS.scaling)
      || sheet.printSettings.printGridlines !== DEFAULT_WORKSHEET_PRINT_SETTINGS.printGridlines
      || sheet.printSettings.printHeadings !== DEFAULT_WORKSHEET_PRINT_SETTINGS.printHeadings
      || !!sheet.printSettings.printArea?.length
      || !!sheet.printSettings.manualRowBreaks?.length
      || !!sheet.printSettings.manualColumnBreaks?.length
      || !!sheet.printSettings.repeatRows
      || !!sheet.printSettings.repeatColumns
      || !!sheet.printSettings.headerFooter
    )) {
      warnings.add("print-settings", "Worksheet print settings are not exported in this increment.", sheet.name);
    }
  }
}

function exportWorksheet(
  workbook: ExcelJS.Workbook,
  source: Worksheet,
  warnings: WarningCollector,
): void {
  const worksheet = workbook.addWorksheet(source.name);
  for (const [colText, width] of Object.entries(source.columnWidths)) {
    const col = Number(colText);
    if (!Number.isFinite(col)) continue;
    worksheet.getColumn(col + 1).width = pixelsToExcelColumnWidth(width);
    warnings.add(
      "dimensions-approximated",
      "Excel column widths and row heights are converted approximately.",
      source.name,
    );
  }
  for (const [rowText, height] of Object.entries(source.rowHeights)) {
    const row = Number(rowText);
    if (!Number.isFinite(row)) continue;
    worksheet.getRow(row + 1).height = pixelsToExcelRowHeight(height);
    warnings.add(
      "dimensions-approximated",
      "Excel column widths and row heights are converted approximately.",
      source.name,
    );
  }
  for (const [colText, hidden] of Object.entries(source.hiddenColumns ?? {})) {
    if (hidden) worksheet.getColumn(Number(colText) + 1).hidden = true;
  }
  for (const [rowText, hidden] of Object.entries(source.hiddenRows ?? {})) {
    if (hidden) {
      const row = worksheet.getRow(Number(rowText) + 1);
      row.hidden = true;
      if (row.height === undefined) row.height = pixelsToExcelRowHeight(DEFAULT_ROW_HEIGHT);
    }
  }
  for (const [rowText, hidden] of Object.entries(source.filteredRows ?? {})) {
    if (hidden) {
      const row = worksheet.getRow(Number(rowText) + 1);
      row.hidden = true;
      if (row.height === undefined) row.height = pixelsToExcelRowHeight(DEFAULT_ROW_HEIGHT);
    }
  }

  for (const key of collectCellsWithBorders(source)) {
    const coord = parseKey(key);
    if (!Number.isFinite(coord.row) || !Number.isFinite(coord.col)) continue;
    const cell = worksheet.getCell(coord.row + 1, coord.col + 1);
    const data = source.cells[key];
    if (data) {
      cell.value = toExcelCellValue(data);
      exportCellFormat(cell, data.format, warnings, source.name);
      const temporalFormat = getDefaultTemporalFormat(data.source);
      if (temporalFormat && !data.format?.displayFormat) cell.numFmt = temporalFormat;
      if (data.source?.kind === "number" && data.source.isPercent && !data.format?.displayFormat) {
        cell.numFmt = data.source.fractionDigits > 0
          ? `0.${"0".repeat(data.source.fractionDigits)}%`
          : "0%";
      }
    }
    exportCellBorders(cell, source, coord.row, coord.col);
  }

  for (const merge of Object.values(source.merges)) {
    worksheet.mergeCells(
      merge.start.row + 1,
      merge.start.col + 1,
      merge.end.row + 1,
      merge.end.col + 1,
    );
  }
  if ((source.frozenRows ?? 0) > 0 || (source.frozenColumns ?? 0) > 0) {
    worksheet.views = [{
      state: "frozen",
      xSplit: source.frozenColumns ?? 0,
      ySplit: source.frozenRows ?? 0,
    }];
  }
}

export async function serializeXlsxWorkbook(
  state: PersistedState,
): Promise<SerializedXlsxWorkbook> {
  if (state.sheetOrder.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  const warnings = new WarningCollector();
  addExportWarnings(state, warnings);
  const workbook = await createExcelWorkbook();
  workbook.calcProperties.fullCalcOnLoad = true;
  workbook.created = new Date(0);
  workbook.modified = new Date(0);
  workbook.lastPrinted = new Date(0);
  for (const sheetId of state.sheetOrder) {
    const sheet = state.sheets[sheetId];
    if (!sheet) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Workbook sheet ${sheetId} is missing.`,
      );
    }
    exportWorksheet(workbook, sheet, warnings);
  }

  const buffer = await workbook.xlsx.writeBuffer();
  return {
    bytes: Uint8Array.from(buffer as unknown as Uint8Array),
    warnings: warnings.toArray(),
  };
}
