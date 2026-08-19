import type ExcelJS from "exceljs";
import type {
  Border as ExcelBorder,
  Cell as ExcelCell,
  CellErrorValue as ExcelCellErrorValue,
  CellFormulaValue as ExcelCellFormulaValue,
  Color as ExcelColor,
  ConditionalFormattingRule as ExcelConditionalFormattingRule,
  Cvfo as ExcelConditionalFormatValueObject,
  Fill as ExcelFill,
  PageSetup as ExcelPageSetup,
  Style as ExcelStyle,
  Table as ExcelTable,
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
import {
  cellKey,
  colToLetter,
  parseKey,
} from "@msheet/core/cell-address";
import { isError } from "@msheet/core/errors";
import {
  getNamedRangeScope,
  isValidNamedRangeName,
  normalizeNamedRangeKey,
} from "@msheet/core/named-ranges";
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
  CellRange,
  CellSource,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatNumberOperand,
  ConditionalFormatRelativeDateOperator,
  ConditionalFormatRule,
  MergeRegion,
  NamedRange,
  PrintMargins,
  PrintPaperSize,
  PrintScaling,
  SelectionRange,
  SpreadsheetTable,
  SpreadsheetTableColumnTotal,
  Worksheet,
  WorksheetHeaderFooterField,
  WorksheetHeaderFooterSections,
  WorksheetPrintSettings,
} from "@msheet/core/types";
import { normalizeSpreadsheetTableStyleOptions } from "@msheet/core/tables";
import { inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import type { PersistedState } from "./SpreadsheetEngine";
import {
  DEFAULT_WORKSHEET_PRINT_SETTINGS,
  normalizeWorksheetPrintSettings,
} from "./print-settings";

export const XLSX_WORKBOOK_EXTENSION = ".xlsx";
export const XLSX_WORKBOOK_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

const MAX_XLSX_COMPRESSED_BYTES = 50 * 1024 * 1024;
const MAX_XLSX_UNCOMPRESSED_BYTES = 250 * 1024 * 1024;
const MAX_XLSX_ARCHIVE_ENTRIES = 10_000;
const MAX_XLSX_NAMED_RANGE_CELLS = 100_000;
const EXCEL_COLUMN_CHARACTER_PIXELS = 7;
const EXCEL_COLUMN_PADDING_PIXELS = 5;
const POINTS_TO_PIXELS = 96 / 72;

// SpreadsheetML's CT_Font children are an ordered sequence. ExcelJS 4.4 emits
// the same children in its own map order, which tolerant readers accept but the
// Open XML SDK correctly rejects. Keep this repair at the XLSX adapter boundary
// until the upstream writer emits schema-ordered font elements.
const SPREADSHEETML_FONT_CHILD_ORDER = [
  "b",
  "i",
  "strike",
  "condense",
  "extend",
  "outline",
  "shadow",
  "u",
  "vertAlign",
  "sz",
  "color",
  "name",
  "family",
  "charset",
  "scheme",
] as const;
const SPREADSHEETML_FONT_CHILD_RANK = new Map<string, number>(
  SPREADSHEETML_FONT_CHILD_ORDER.map((name, index) => [name, index]),
);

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
  | "protection"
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

  const workbookXml = await archive.file("xl/workbook.xml")!.async("string");
  const definedNamePattern = /<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/gi;
  for (const match of workbookXml.matchAll(definedNamePattern)) {
    if (/\bname=["']_xlnm\./i.test(match[1] ?? "")) continue;
    const reference = (match[2] ?? "")
      .replace(/&apos;/g, "'")
      .replace(/&quot;/g, '"')
      .replace(/&gt;/g, ">")
      .replace(/&lt;/g, "<")
      .replace(/&amp;/g, "&");
    const parsed = parseDefinedNameRange(reference);
    if (!parsed) continue;
    const cellCount = (parsed.range.end.row - parsed.range.start.row + 1)
      * (parsed.range.end.col - parsed.range.start.col + 1);
    if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
      throw new XlsxWorkbookFormatError(
        "file-too-large",
        "An XLSX named range exceeds the supported expansion limit.",
      );
    }
  }

  const names = entries.map((entry) => entry.name.toLowerCase());
  if (names.some((name) => name.startsWith("xl/charts/"))) {
    warnings.add("charts", "Charts are not imported in this XLSX baseline.");
  }
  if (names.some((name) => name.startsWith("xl/threadedcomments/"))) {
    warnings.add(
      "notes",
      "Threaded comments are not imported by the ExcelJS codec; use the first-party codec to preserve them.",
    );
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

  for (const entry of entries) {
    const name = entry.name.toLowerCase();
    if (
      !(name.startsWith("xl/worksheets/") || name.startsWith("xl/tables/"))
      || !name.endsWith(".xml")
    ) {
      continue;
    }
    const xml = await entry.async("string");
    if (
      /<(?:customFilters|filters|dynamicFilter|colorFilter|iconFilter|sortState)\b/i.test(xml)
      || /<top10\b/i.test(xml)
    ) {
      warnings.add(
        "tables-and-filters",
        "XLSX filter criteria and sort state are imported as the current visible row state.",
      );
    }
    if (/<calculatedColumnFormula\b/i.test(xml)) {
      warnings.add(
        "tables-and-filters",
        "Calculated table-column metadata is imported as ordinary cell formulas.",
      );
    }
    if (/<(?:rowBreaks|colBreaks)\b/i.test(xml)) {
      warnings.add(
        "print-settings",
        "Manual XLSX page breaks are not imported.",
      );
    }
    if (/<cfRule\b[^>]*\bstopIfTrue=["'](?:1|true)["']/i.test(xml)) {
      warnings.add(
        "conditional-formats",
        "Conditional-format stop-if-true metadata is not imported.",
      );
    }
  }
}

function repairExcelJsFontElementOrder(stylesXml: string): string {
  return stylesXml.replace(
    /<font\b([^>]*)>([\s\S]*?)<\/font>/g,
    (fontXml, attributes: string, body: string) => {
      const childPattern = /<((?:[A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*)\b[^>]*(?:\/>|>[\s\S]*?<\/\1\s*>)/g;
      const children = [...body.matchAll(childPattern)];
      if (children.length < 2) return fontXml;

      let cursor = 0;
      for (const child of children) {
        if (body.slice(cursor, child.index).trim() !== "") return fontXml;
        cursor = (child.index ?? 0) + child[0].length;
      }
      if (body.slice(cursor).trim() !== "") return fontXml;

      const orderedChildren = children
        .map((child, index) => {
          const qualifiedName = child[1] ?? "";
          const localName = qualifiedName.slice(qualifiedName.lastIndexOf(":") + 1);
          return {
            xml: child[0],
            index,
            rank: SPREADSHEETML_FONT_CHILD_RANK.get(localName)
              ?? Number.MAX_SAFE_INTEGER,
          };
        })
        .sort((left, right) => left.rank - right.rank || left.index - right.index);

      return `<font${attributes}>${orderedChildren.map((child) => child.xml).join("")}</font>`;
    },
  );
}

async function repairExcelJsWorkbookXml(bytes: Uint8Array): Promise<Uint8Array> {
  const module = await import("jszip");
  const archive = await module.default.loadAsync(bytes);
  const stylesEntry = archive.file("xl/styles.xml");
  if (!stylesEntry) return bytes;

  const stylesXml = await stylesEntry.async("string");
  const repairedStylesXml = repairExcelJsFontElementOrder(stylesXml);
  if (repairedStylesXml === stylesXml) return bytes;

  archive.file("xl/styles.xml", repairedStylesXml);
  return archive.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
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
  if (cell.protection?.locked === false || cell.protection?.hidden === true) {
    warnings.add(
      "protection",
      "Cell lock and hidden-formula styles are not imported by the ExcelJS codec.",
      sheetName,
    );
  }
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
  if (cell.note) {
    warnings.add(
      "notes",
      "Cell note metadata is not preserved by the ExcelJS codec; ordinary cell content is retained.",
      sheetName,
    );
  }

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
  if (!startText) return null;
  const start = parseA1Cell(startText);
  const end = parseA1Cell(endText ?? startText);
  return start && end ? { start, end } : null;
}

function rangeToA1(
  range: Pick<CellRange, "start" | "end">,
  absolute = false,
): string {
  const prefix = absolute ? "$" : "";
  const start = `${prefix}${colToLetter(range.start.col)}${prefix}${range.start.row + 1}`;
  const end = `${prefix}${colToLetter(range.end.col)}${prefix}${range.end.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function parseA1Range(reference: string): CellRange | null {
  const parsed = parseMergeRange(reference.trim());
  return parsed
    ? {
        start: parsed.start,
        end: parsed.end,
      }
    : null;
}

function quoteExcelSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function parseDefinedNameRange(
  reference: string,
): { sheetName: string; range: CellRange } | null {
  const separator = reference.lastIndexOf("!");
  if (separator <= 0) return null;
  const rawSheetName = reference.slice(0, separator).trim();
  const sheetName = rawSheetName.startsWith("'") && rawSheetName.endsWith("'")
    ? rawSheetName.slice(1, -1).replace(/''/g, "'")
    : rawSheetName;
  const range = parseA1Range(reference.slice(separator + 1));
  return sheetName && range ? { sheetName, range } : null;
}

function importNamedRanges(
  workbook: ExcelJS.Workbook,
  sheetIdsByName: ReadonlyMap<string, string>,
  warnings: WarningCollector,
): Record<string, NamedRange> {
  const result: Record<string, NamedRange> = {};
  const models = workbook.definedNames.model as Array<{
    localSheetId?: number;
    name?: string;
    ranges?: string[];
  }>;
  for (const model of models ?? []) {
    const name = model.name?.trim();
    const references = model.ranges ?? [];
    const parsed = references.length === 1
      ? parseDefinedNameRange(references[0]!)
      : null;
    const sheetId = parsed ? sheetIdsByName.get(parsed.sheetName) : undefined;
    if (
      model.localSheetId !== undefined
      || !name
      || !isValidNamedRangeName(name)
      || !parsed
      || !sheetId
    ) {
      warnings.add(
        "named-ranges",
        "Formula-based, multi-area, invalid, and worksheet-scoped names are not imported.",
      );
      continue;
    }
    const key = normalizeNamedRangeKey(name);
    if (result[key]) {
      warnings.add("named-ranges", "Duplicate named ranges are not imported.");
      continue;
    }
    result[key] = {
      name,
      sheetId,
      start: parsed.range.start,
      end: parsed.range.end,
    };
  }
  return result;
}

interface ExcelTableModelCompat {
  name?: string;
  displayName?: string;
  tableRef?: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  columns?: Array<{
    name?: string;
    filterButton?: boolean;
    totalsRowFunction?: string;
    totalsRowFormula?: string;
  }>;
  style?: {
    theme?: string;
    showFirstColumn?: boolean;
    showLastColumn?: boolean;
    showRowStripes?: boolean;
    showColumnStripes?: boolean;
  };
}

const TABLE_TOTAL_FUNCTIONS = new Set<SpreadsheetTableColumnTotal["function"]>([
  "none",
  "sum",
  "average",
  "count",
  "countNums",
  "min",
  "max",
  "stdDev",
  "var",
]);

function importWorksheetTables(
  worksheet: ExcelWorksheet,
  sheetId: string,
  sheetPosition: number,
  warnings: WarningCollector,
): Record<string, SpreadsheetTable> {
  const result: Record<string, SpreadsheetTable> = {};
  const excelTables = worksheet.getTables() as unknown as ExcelTable[];
  excelTables.forEach((excelTable, tableIndex) => {
    const model = (excelTable as ExcelTable & { model: ExcelTableModelCompat }).model;
    const range = model.tableRef ? parseA1Range(model.tableRef) : null;
    const name = model.displayName?.trim() || model.name?.trim();
    const width = range ? range.end.col - range.start.col + 1 : 0;
    if (!range || !name || width <= 0 || model.columns?.length !== width) {
      warnings.add(
        "tables-and-filters",
        "A table with unsupported bounds or column metadata was imported as ordinary cells.",
        worksheet.name,
      );
      return;
    }

    const id = `xlsx-table-${sheetPosition + 1}-${tableIndex + 1}`;
    const hasHeaders = model.headerRow !== false;
    const showTotals = model.totalsRow === true;
    const columns = model.columns.map((column, index) => {
      const totalFunction = column.totalsRowFunction;
      const total = showTotals && totalFunction !== "none" && totalFunction && TABLE_TOTAL_FUNCTIONS.has(
        totalFunction as SpreadsheetTableColumnTotal["function"],
      )
        ? {
            function: totalFunction as SpreadsheetTableColumnTotal["function"],
          }
        : undefined;
      if (totalFunction === "custom" || column.totalsRowFormula) {
        warnings.add(
          "tables-and-filters",
          "Custom table total formulas remain as cell formulas without table-total metadata.",
          worksheet.name,
        );
      }
      return {
        id: `column_${index + 1}`,
        name: column.name?.trim() || `Column${index + 1}`,
        index,
        ...(total ? { total } : {}),
      };
    });
    result[id] = {
      id,
      name,
      sheetId,
      range,
      hasHeaders,
      ...(showTotals ? { showTotals: true } : {}),
      style: {
        showHeaderRow: hasHeaders,
        showFilterButtons: hasHeaders && model.columns.some((column) => column.filterButton === true),
        bandedRows: model.style?.showRowStripes === true,
        bandedColumns: model.style?.showColumnStripes === true,
        firstColumn: model.style?.showFirstColumn === true,
        lastColumn: model.style?.showLastColumn === true,
      },
      columns,
    };
    if (model.style?.theme && model.style.theme !== "TableStyleMedium2") {
      warnings.add(
        "tables-and-filters",
        "Excel table theme colors are approximated with the msheet table palette.",
        worksheet.name,
      );
    }
  });
  return result;
}

function parseExcelAutoFilter(
  autoFilter: ExcelWorksheet["autoFilter"],
): CellRange | null {
  if (!autoFilter) return null;
  if (typeof autoFilter === "string") return parseA1Range(autoFilter);
  const parseEndpoint = (
    endpoint: string | { row: number; column: number },
  ): { row: number; col: number } | null => (
    typeof endpoint === "string"
      ? parseA1Cell(endpoint)
      : Number.isFinite(endpoint.row) && Number.isFinite(endpoint.column)
        ? { row: endpoint.row - 1, col: endpoint.column - 1 }
        : null
  );
  const start = parseEndpoint(autoFilter.from);
  const end = parseEndpoint(autoFilter.to);
  return start && end ? { start, end } : null;
}

const MM_PER_INCH = 25.4;
const EXCEL_PAPER_SIZES: Record<Extract<PrintPaperSize, { kind: "preset" }>["id"], number> = {
  letter: 1,
  legal: 5,
  tabloid: 3,
  a3: 8,
  a4: 9,
  a5: 11,
};
const PRINT_MARGIN_PRESETS: Record<
  Extract<PrintMargins, { kind: "preset" }>["id"],
  { top: number; right: number; bottom: number; left: number }
> = {
  normal: { top: 0.75, right: 0.7, bottom: 0.75, left: 0.7 },
  narrow: { top: 0.75, right: 0.25, bottom: 0.75, left: 0.25 },
  wide: { top: 1, right: 1, bottom: 1, left: 1 },
};

function approximatelyEqual(left: number | undefined, right: number): boolean {
  return typeof left === "number" && Math.abs(left - right) < 0.001;
}

function importPrintPaperSize(
  pageSetup: Partial<ExcelPageSetup>,
  warnings: WarningCollector,
  sheetName: string,
): PrintPaperSize {
  if (pageSetup.paperSize === undefined) {
    return { ...DEFAULT_WORKSHEET_PRINT_SETTINGS.paperSize };
  }
  const entry = Object.entries(EXCEL_PAPER_SIZES).find(([, value]) => value === pageSetup.paperSize);
  if (entry) {
    return { kind: "preset", id: entry[0] as Extract<PrintPaperSize, { kind: "preset" }>["id"] };
  }
  warnings.add(
    "print-settings",
    "Unsupported Excel paper sizes are imported as A4.",
    sheetName,
  );
  return { kind: "preset", id: "a4" };
}

function importPrintMargins(
  pageSetup: Partial<ExcelPageSetup>,
  warnings: WarningCollector,
  sheetName: string,
): PrintMargins {
  const margins = pageSetup.margins;
  if (!margins) return { ...DEFAULT_WORKSHEET_PRINT_SETTINGS.margins };
  const preset = Object.entries(PRINT_MARGIN_PRESETS).find(([, candidate]) => (
    approximatelyEqual(margins.top, candidate.top)
    && approximatelyEqual(margins.right, candidate.right)
    && approximatelyEqual(margins.bottom, candidate.bottom)
    && approximatelyEqual(margins.left, candidate.left)
  ));
  if (
    !approximatelyEqual(margins.header, 0.3)
    || !approximatelyEqual(margins.footer, 0.3)
  ) {
    warnings.add(
      "print-settings",
      "Header and footer margin distances are not represented by msheet.",
      sheetName,
    );
  }
  if (preset) {
    return { kind: "preset", id: preset[0] as Extract<PrintMargins, { kind: "preset" }>["id"] };
  }
  return {
    kind: "custom",
    topMm: (margins.top ?? 0.75) * MM_PER_INCH,
    rightMm: (margins.right ?? 0.7) * MM_PER_INCH,
    bottomMm: (margins.bottom ?? 0.75) * MM_PER_INCH,
    leftMm: (margins.left ?? 0.7) * MM_PER_INCH,
  };
}

function importPrintScaling(pageSetup: Partial<ExcelPageSetup>): PrintScaling {
  if (pageSetup.fitToPage) {
    const width = pageSetup.fitToWidth ?? 1;
    const height = pageSetup.fitToHeight ?? 1;
    if (width === 1 && height === 0) return { kind: "fit-width" };
    if (width === 0 && height === 1) return { kind: "fit-height" };
    return { kind: "fit-page" };
  }
  const scale = pageSetup.scale ?? 100;
  return scale === 100
    ? { kind: "actual" }
    : { kind: "percentage", percentage: scale };
}

function importPrintArea(value: string | undefined): SelectionRange[] | undefined {
  if (!value) return undefined;
  const ranges = value
    .split("&&")
    .map((part) => parseA1Range(part))
    .filter((range): range is CellRange => !!range)
    .map((range) => ({ start: range.start, end: range.end }));
  return ranges.length > 0 ? ranges : undefined;
}

function importPrintTitleRange(
  value: string | undefined,
  axis: "row" | "column",
): { start: number; end: number } | undefined {
  if (!value) return undefined;
  const match = axis === "row"
    ? value.replace(/\$/g, "").match(/^(\d+):(\d+)$/)
    : value.replace(/\$/g, "").match(/^([A-Z]+):([A-Z]+)$/i);
  if (!match) return undefined;
  if (axis === "row") {
    return {
      start: Number(match[1]) - 1,
      end: Number(match[2]) - 1,
    };
  }
  const start = parseA1Cell(`${match[1]}1`)?.col;
  const end = parseA1Cell(`${match[2]}1`)?.col;
  return start === undefined || end === undefined ? undefined : { start, end };
}

const EXCEL_HEADER_FOOTER_FIELDS: Record<string, WorksheetHeaderFooterField["kind"]> = {
  "&P": "page-number",
  "&N": "page-count",
  "&F": "workbook-name",
  "&A": "sheet-name",
  "&D": "date",
  "&T": "time",
};

function importHeaderFooterField(value: string): WorksheetHeaderFooterField | null {
  const fieldKind = EXCEL_HEADER_FOOTER_FIELDS[value];
  if (fieldKind) return { kind: fieldKind } as WorksheetHeaderFooterField;
  const escaped = value.replace(/&&/g, "\u0000");
  if (escaped.includes("&")) return null;
  return { kind: "text", text: escaped.replace(/\u0000/g, "&") };
}

function importHeaderFooterSections(
  value: string | undefined,
  warnings: WarningCollector,
  sheetName: string,
): WorksheetHeaderFooterSections | undefined {
  if (!value) return undefined;
  const raw: Record<"left" | "center" | "right", string> = {
    left: "",
    center: "",
    right: "",
  };
  const encodedValue = value.replace(/&&/g, "\u0000");
  const markerPattern = /&([LCR])/g;
  const markers = [...encodedValue.matchAll(markerPattern)];
  if (markers.length === 0) {
    raw.center = encodedValue;
  } else {
    if ((markers[0]?.index ?? 0) > 0) raw.center = encodedValue.slice(0, markers[0]!.index);
    markers.forEach((marker, index) => {
      const key = marker[1] === "L" ? "left" : marker[1] === "R" ? "right" : "center";
      const start = (marker.index ?? 0) + marker[0].length;
      const end = markers[index + 1]?.index ?? encodedValue.length;
      raw[key] = encodedValue.slice(start, end);
    });
  }
  const result: WorksheetHeaderFooterSections = {};
  for (const key of ["left", "center", "right"] as const) {
    if (!raw[key]) continue;
    const field = importHeaderFooterField(raw[key].replace(/\u0000/g, "&&"));
    if (field) result[key] = field;
    else {
      warnings.add(
        "print-settings",
        "Rich or composite header and footer fields are not imported.",
        sheetName,
      );
    }
  }
  return Object.keys(result).length > 0 ? result : undefined;
}

function importWorksheetPrintSettings(
  worksheet: ExcelWorksheet,
  warnings: WarningCollector,
): WorksheetPrintSettings {
  const pageSetup = worksheet.pageSetup ?? {};
  const headerFooter = worksheet.headerFooter ?? {};
  if (headerFooter.differentFirst || headerFooter.differentOddEven) {
    warnings.add(
      "print-settings",
      "First-page and even-page header/footer variants are not imported.",
      worksheet.name,
    );
  }
  const header = importHeaderFooterSections(headerFooter.oddHeader, warnings, worksheet.name);
  const footer = importHeaderFooterSections(headerFooter.oddFooter, warnings, worksheet.name);
  const printArea = importPrintArea(pageSetup.printArea);
  const repeatRows = importPrintTitleRange(pageSetup.printTitlesRow, "row");
  const repeatColumns = importPrintTitleRange(pageSetup.printTitlesColumn, "column");
  return normalizeWorksheetPrintSettings({
    orientation: pageSetup.orientation === "landscape" ? "landscape" : "portrait",
    paperSize: importPrintPaperSize(pageSetup, warnings, worksheet.name),
    margins: importPrintMargins(pageSetup, warnings, worksheet.name),
    scaling: importPrintScaling(pageSetup),
    printGridlines: pageSetup.showGridLines === true,
    printHeadings: pageSetup.showRowColHeaders === true,
    ...(printArea ? { printArea } : {}),
    ...(repeatRows ? { repeatRows } : {}),
    ...(repeatColumns ? { repeatColumns } : {}),
    ...(header || footer
      ? { headerFooter: { ...(header ? { header } : {}), ...(footer ? { footer } : {}) } }
      : {}),
  });
}

interface ExcelConditionalRuleCompat {
  type?: string;
  priority?: number;
  formulae?: unknown[];
  operator?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  text?: string;
  timePeriod?: string;
  style?: Partial<ExcelStyle>;
  cfvo?: Array<{ type?: string; value?: unknown }>;
  color?: Partial<ExcelColor>[] | Partial<ExcelColor>;
  showValue?: boolean;
}

function importConditionalFormatStyle(
  style: Partial<ExcelStyle> | undefined,
  warnings: WarningCollector,
  sheetName: string,
): CellFormat {
  if (!style) return {};
  const format: CellFormat = {};
  const font = style.font;
  if (font?.bold) format.bold = true;
  if (font?.italic) format.italic = true;
  if (font?.strike) format.strikethrough = true;
  if (font?.underline && font.underline !== "none") format.underline = true;
  if (font?.name) format.fontFamily = font.name;
  if (typeof font?.size === "number") format.fontSize = font.size;
  const textColor = readExcelColor(font?.color, warnings, sheetName);
  if (textColor) format.textColor = textColor;

  const fill = style.fill as ExcelFill | null | undefined;
  if (fill?.type === "pattern" && fill.pattern === "solid") {
    const bgColor = readExcelColor(fill.fgColor, warnings, sheetName);
    if (bgColor) format.bgColor = bgColor;
  } else if (fill && !(fill.type === "pattern" && fill.pattern === "none")) {
    warnings.add(
      "conditional-formats",
      "Patterned and gradient conditional-format fills are not imported.",
      sheetName,
    );
  }
  const alignment = style.alignment;
  if (alignment?.horizontal === "left" || alignment?.horizontal === "center" || alignment?.horizontal === "right") {
    format.align = alignment.horizontal;
  }
  if (alignment?.vertical === "top" || alignment?.vertical === "middle" || alignment?.vertical === "bottom") {
    format.verticalAlign = alignment.vertical;
  }
  if (alignment?.wrapText) format.wrapStyle = "wrap";
  if (typeof alignment?.indent === "number" && alignment.indent > 0) format.indent = alignment.indent;
  if (typeof style.numFmt === "string" && style.numFmt !== "General") {
    format.displayFormat = style.numFmt;
  }
  if (hasModelEntries(style.border) || hasModelEntries(style.protection)) {
    warnings.add(
      "conditional-formats",
      "Conditional-format borders and protection settings are not imported.",
      sheetName,
    );
  }
  return format;
}

function exportConditionalFormatStyle(format: CellFormat): Partial<ExcelStyle> {
  const style: Partial<ExcelStyle> = {};
  if (
    format.bold !== undefined
    || format.italic !== undefined
    || format.underline !== undefined
    || format.strikethrough !== undefined
    || format.fontFamily
    || format.fontSize !== undefined
    || format.textColor
  ) {
    style.font = {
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
  if (fillColor) style.fill = { type: "pattern", pattern: "solid", fgColor: fillColor };
  if (format.align || format.verticalAlign || format.wrapStyle || format.indent !== undefined) {
    style.alignment = {
      ...(format.align ? { horizontal: format.align } : {}),
      ...(format.verticalAlign ? { vertical: format.verticalAlign } : {}),
      ...(format.wrapStyle ? { wrapText: format.wrapStyle === "wrap" } : {}),
      ...(format.indent !== undefined ? { indent: format.indent } : {}),
    };
  }
  if (format.displayFormat) style.numFmt = format.displayFormat;
  return style;
}

function importConditionalOperand(value: unknown): ConditionalFormatNumberOperand | null {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value !== "string" || value.trim() === "") return null;
  const trimmed = value.trim();
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed)) {
    const numeric = Number(trimmed);
    if (Number.isFinite(numeric)) return numeric;
  }
  return { kind: "formula", formula: trimmed.startsWith("=") ? trimmed : `=${trimmed}` };
}

const IMPORT_CELL_IS_OPERATORS: Record<string, Extract<ConditionalFormatCondition, { type: "cellValue" }>["operator"]> = {
  equal: "equalTo",
  notEqual: "notEqualTo",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessThanOrEqual",
  between: "between",
  notBetween: "notBetween",
};

const EXPORT_CELL_IS_OPERATORS: Record<
  Extract<ConditionalFormatCondition, { type: "cellValue" }>["operator"],
  string
> = {
  equalTo: "equal",
  notEqualTo: "notEqual",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessThanOrEqual",
  between: "between",
  notBetween: "notBetween",
};

function importConditionalFormatStop(
  value: { type?: string; value?: unknown } | undefined,
  fallback: "min" | "mid" | "max",
): ConditionalFormatColorScaleStop {
  switch (value?.type) {
    case "min":
    case "autoMin":
      return { type: "min" };
    case "max":
    case "autoMax":
      return { type: "max" };
    case "num":
      return { type: "number", value: Number(value.value ?? 0) };
    case "percent":
      return { type: "percent", value: Number(value.value ?? 0) };
    case "percentile":
      return { type: "percentile", value: Number(value.value ?? 0) };
    case "formula":
      return {
        type: "formula",
        value: {
          kind: "formula",
          formula: String(value.value ?? "").startsWith("=")
            ? String(value.value ?? "")
            : `=${String(value.value ?? "")}`,
        },
      };
    default:
      return { type: fallback };
  }
}

function exportConditionalFormatStop(
  stop: ConditionalFormatColorScaleStop,
): ExcelConditionalFormatValueObject {
  switch (stop.type) {
    case "min":
    case "max":
      return { type: stop.type };
    case "mid":
      return { type: "percentile", value: 50 };
    case "number":
      return { type: "num", value: stop.value };
    case "percent":
    case "percentile":
      return { type: stop.type, value: stop.value };
    case "formula":
      return {
        type: "formula",
        value: stop.value.formula.replace(/^=/, ""),
      } as unknown as ExcelConditionalFormatValueObject;
  }
}

function importConditionalFormatCondition(
  rule: ExcelConditionalRuleCompat,
  warnings: WarningCollector,
  sheetName: string,
): ConditionalFormatCondition | null {
  switch (rule.type) {
    case "cellIs": {
      const operator = rule.operator ? IMPORT_CELL_IS_OPERATORS[rule.operator] : undefined;
      const value = importConditionalOperand(rule.formulae?.[0]);
      if (!operator || value === null) return null;
      if (operator === "between" || operator === "notBetween") {
        const value2 = importConditionalOperand(rule.formulae?.[1]);
        return value2 === null ? null : { type: "cellValue", operator, value, value2 };
      }
      return { type: "cellValue", operator, value };
    }
    case "expression": {
      const formula = rule.formulae?.[0];
      return typeof formula === "string" && formula.trim()
        ? { type: "formula", formula: formula.startsWith("=") ? formula : `=${formula}` }
        : null;
    }
    case "containsText":
      if (rule.operator === "containsText") {
        const formula = typeof rule.formulae?.[0] === "string" ? rule.formulae[0] : "";
        const formulaText = formula.match(/SEARCH\("((?:""|[^"])*)",/i)?.[1]
          ?.replace(/""/g, '"');
        const text = typeof rule.text === "string" ? rule.text : formulaText;
        if (text !== undefined) {
          return { type: "text", operator: "contains", value: text };
        }
      }
      if (rule.operator === "containsBlanks") return { type: "blank", operator: "blank" };
      if (rule.operator === "notContainsBlanks") return { type: "blank", operator: "nonBlank" };
      if (rule.operator === "containsErrors") return { type: "error", operator: "error" };
      if (rule.operator === "notContainsErrors") return { type: "error", operator: "nonError" };
      return null;
    case "top10":
      return {
        type: "rankedValues",
        direction: rule.bottom ? "bottom" : "top",
        mode: rule.percent ? "percent" : "count",
        value: Math.max(1, rule.rank ?? 10),
      };
    case "aboveAverage":
      return {
        type: "averageValues",
        operator: rule.aboveAverage === false ? "belowAverage" : "aboveAverage",
      };
    case "timePeriod": {
      const supported = new Set([
        "today", "yesterday", "tomorrow", "last7Days", "lastWeek", "thisWeek",
        "nextWeek", "lastMonth", "thisMonth", "nextMonth",
      ]);
      return rule.timePeriod && supported.has(rule.timePeriod)
        ? { type: "date", operator: rule.timePeriod as ConditionalFormatRelativeDateOperator }
        : null;
    }
    case "colorScale": {
      const colors = Array.isArray(rule.color) ? rule.color : [];
      if (colors.length !== 2 && colors.length !== 3) return null;
      const mappedColors = colors.map((color) => readExcelColor(color, warnings, sheetName));
      if (mappedColors.some((color) => !color)) return null;
      const stops = rule.cfvo ?? [];
      return colors.length === 3
        ? {
            type: "colorScale",
            minColor: mappedColors[0]!,
            min: importConditionalFormatStop(stops[0], "min"),
            midColor: mappedColors[1]!,
            mid: importConditionalFormatStop(stops[1], "mid"),
            maxColor: mappedColors[2]!,
            max: importConditionalFormatStop(stops[2], "max"),
          }
        : {
            type: "colorScale",
            minColor: mappedColors[0]!,
            min: importConditionalFormatStop(stops[0], "min"),
            maxColor: mappedColors[1]!,
            max: importConditionalFormatStop(stops[1], "max"),
          };
    }
    case "dataBar": {
      const color = Array.isArray(rule.color) ? rule.color[0] : rule.color;
      const mappedColor = readExcelColor(color, warnings, sheetName);
      if (!mappedColor) return null;
      const stops = rule.cfvo ?? [];
      return {
        type: "dataBar",
        color: mappedColor,
        min: importConditionalFormatStop(stops[0], "min") as ConditionalFormatDataBarStop,
        max: importConditionalFormatStop(stops[1], "max") as ConditionalFormatDataBarStop,
        showValue: rule.showValue !== false,
      };
    }
    default:
      return null;
  }
}

function importConditionalFormats(
  worksheet: ExcelWorksheet,
  warnings: WarningCollector,
): ConditionalFormatRule[] | undefined {
  const internals = worksheet as ExcelWorksheet & {
    conditionalFormattings?: Array<{ ref?: string; rules?: ExcelConditionalRuleCompat[] }>;
  };
  const result: ConditionalFormatRule[] = [];
  let id = 0;
  for (const group of internals.conditionalFormattings ?? []) {
    const ranges = (group.ref ?? "")
      .split(/\s+/)
      .map(parseA1Range)
      .filter((range): range is CellRange => !!range);
    for (const rule of group.rules ?? []) {
      const condition = importConditionalFormatCondition(rule, warnings, worksheet.name);
      if (!condition || ranges.length === 0) {
        warnings.add(
          "conditional-formats",
          "Unsupported conditional-format rule types are not imported.",
          worksheet.name,
        );
        continue;
      }
      id += 1;
      result.push({
        id: `xlsx-cf-${id}`,
        ranges: ranges.map((range) => ({ start: { ...range.start }, end: { ...range.end } })),
        priority: Number.isFinite(rule.priority) ? rule.priority! : id,
        condition,
        format: importConditionalFormatStyle(rule.style, warnings, worksheet.name),
      });
    }
  }
  return result.length > 0 ? result : undefined;
}

function excelConditionalOperand(value: ConditionalFormatNumberOperand): string {
  return typeof value === "number" ? String(value) : value.formula.replace(/^=/, "");
}

function exportConditionalFormatRule(
  rule: ConditionalFormatRule,
  warnings: WarningCollector,
  sheetName: string,
): ExcelConditionalFormattingRule | null {
  if (rule.scope || rule.stopIfTrue) {
    warnings.add(
      "conditional-formats",
      "Pivot scope and stop-if-true metadata are not exported to XLSX.",
      sheetName,
    );
  }
  const base = {
    priority: rule.priority,
    style: exportConditionalFormatStyle(rule.format),
  };
  const condition = rule.condition;
  switch (condition.type) {
    case "cellValue":
      return {
        ...base,
        type: "cellIs",
        operator: EXPORT_CELL_IS_OPERATORS[condition.operator],
        formulae: [
          excelConditionalOperand(condition.value),
          ...(condition.operator === "between" || condition.operator === "notBetween"
            ? [excelConditionalOperand(condition.value2)]
            : []),
        ],
      } as ExcelConditionalFormattingRule;
    case "formula":
      return {
        ...base,
        type: "expression",
        formulae: [condition.formula.replace(/^=/, "")],
      } as ExcelConditionalFormattingRule;
    case "text":
      if (condition.operator === "contains" && typeof condition.value === "string") {
        return {
          ...base,
          type: "containsText",
          operator: "containsText",
          text: condition.value,
        } as ExcelConditionalFormattingRule;
      }
      break;
    case "blank":
      return {
        ...base,
        type: "containsText",
        operator: condition.operator === "blank" ? "containsBlanks" : "notContainsBlanks",
      } as ExcelConditionalFormattingRule;
    case "error":
      return {
        ...base,
        type: "containsText",
        operator: condition.operator === "error" ? "containsErrors" : "notContainsErrors",
      } as ExcelConditionalFormattingRule;
    case "rankedValues":
      return {
        ...base,
        type: "top10",
        rank: condition.value,
        percent: condition.mode === "percent",
        bottom: condition.direction === "bottom",
      } as ExcelConditionalFormattingRule;
    case "averageValues":
      if (condition.operator === "aboveAverage" || condition.operator === "belowAverage") {
        return {
          ...base,
          type: "aboveAverage",
          aboveAverage: condition.operator === "aboveAverage",
        } as ExcelConditionalFormattingRule;
      }
      break;
    case "date":
      if (typeof condition.operator === "string" && !condition.operator.startsWith("date")) {
        return {
          ...base,
          type: "timePeriod",
          timePeriod: condition.operator,
        } as ExcelConditionalFormattingRule;
      }
      break;
    case "colorScale": {
      const hasMid = !!condition.midColor;
      const colors = [condition.minColor, ...(hasMid ? [condition.midColor!] : []), condition.maxColor]
        .map(toExcelColor);
      if (colors.some((color) => !color)) break;
      return {
        ...base,
        type: "colorScale",
        cfvo: [
          exportConditionalFormatStop(condition.min ?? { type: "min" }),
          ...(hasMid ? [exportConditionalFormatStop(condition.mid ?? { type: "mid" })] : []),
          exportConditionalFormatStop(condition.max ?? { type: "max" }),
        ],
        color: colors,
      } as ExcelConditionalFormattingRule;
    }
    case "dataBar": {
      const color = toExcelColor(condition.color);
      if (!color) break;
      if (condition.negativeColor || condition.axisColor || condition.showValue === false) {
        warnings.add(
          "conditional-formats",
          "Custom negative/axis data-bar colors and hidden values are not exported.",
          sheetName,
        );
      }
      return {
        ...base,
        type: "dataBar",
        cfvo: [
          exportConditionalFormatStop(condition.min ?? { type: "min" }),
          exportConditionalFormatStop(condition.max ?? { type: "max" }),
        ],
        color,
        showValue: condition.showValue !== false,
      } as ExcelConditionalFormattingRule;
    }
    case "duplicateValues":
      break;
  }
  warnings.add(
    "conditional-formats",
    "Unsupported conditional-format rule types are not exported.",
    sheetName,
  );
  return null;
}

function exportHeaderFooterField(field: WorksheetHeaderFooterField): string {
  switch (field.kind) {
    case "text":
      return field.text.replace(/&/g, "&&");
    case "page-number":
      return "&P";
    case "page-count":
      return "&N";
    case "workbook-name":
      return "&F";
    case "sheet-name":
      return "&A";
    case "date":
      return "&D";
    case "time":
      return "&T";
  }
}

function exportHeaderFooterSections(
  sections: WorksheetHeaderFooterSections | undefined,
): string | undefined {
  if (!sections) return undefined;
  const value = [
    sections.left ? `&L${exportHeaderFooterField(sections.left)}` : "",
    sections.center ? `&C${exportHeaderFooterField(sections.center)}` : "",
    sections.right ? `&R${exportHeaderFooterField(sections.right)}` : "",
  ].join("");
  return value || undefined;
}

function exportPrintMargins(margins: PrintMargins): ExcelPageSetup["margins"] {
  const value = margins.kind === "preset"
    ? PRINT_MARGIN_PRESETS[margins.id]
    : {
        top: margins.topMm / MM_PER_INCH,
        right: margins.rightMm / MM_PER_INCH,
        bottom: margins.bottomMm / MM_PER_INCH,
        left: margins.leftMm / MM_PER_INCH,
      };
  return {
    ...value,
    header: 0.3,
    footer: 0.3,
  };
}

function exportPrintScaling(scaling: PrintScaling): Partial<ExcelPageSetup> {
  switch (scaling.kind) {
    case "actual":
      return { fitToPage: false, scale: 100 };
    case "percentage":
      return { fitToPage: false, scale: scaling.percentage };
    case "fit-width":
      return { fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
    case "fit-height":
      return { fitToPage: true, fitToWidth: 0, fitToHeight: 1 };
    case "fit-page":
      return { fitToPage: true, fitToWidth: 1, fitToHeight: 1 };
  }
}

function applyWorksheetPrintSettings(
  worksheet: ExcelWorksheet,
  source: Worksheet,
  warnings: WarningCollector,
): void {
  const settings = normalizeWorksheetPrintSettings(source.printSettings);
  worksheet.pageSetup = {
    orientation: settings.orientation,
    paperSize: EXCEL_PAPER_SIZES[settings.paperSize.kind === "preset" ? settings.paperSize.id : "a4"],
    margins: exportPrintMargins(settings.margins),
    ...exportPrintScaling(settings.scaling),
    showGridLines: settings.printGridlines,
    showRowColHeaders: settings.printHeadings,
    ...(settings.printArea?.length
      ? { printArea: settings.printArea.map((range) => rangeToA1(range)).join("&&") }
      : {}),
    ...(settings.repeatRows
      ? { printTitlesRow: `${settings.repeatRows.start + 1}:${settings.repeatRows.end + 1}` }
      : {}),
    ...(settings.repeatColumns
      ? {
          printTitlesColumn: `${colToLetter(settings.repeatColumns.start)}:${colToLetter(settings.repeatColumns.end)}`,
        }
      : {}),
  };
  if (settings.paperSize.kind === "custom") {
    warnings.add(
      "print-settings",
      "Custom paper dimensions are exported as A4.",
      source.name,
    );
  }
  const header = exportHeaderFooterSections(settings.headerFooter?.header);
  const footer = exportHeaderFooterSections(settings.headerFooter?.footer);
  if (header || footer) {
    worksheet.headerFooter = {
      ...(header ? { oddHeader: header } : {}),
      ...(footer ? { oddFooter: footer } : {}),
    };
  }
  for (const row of settings.manualRowBreaks ?? []) {
    worksheet.getRow(row + 1).addPageBreak();
  }
  if ((settings.manualColumnBreaks?.length ?? 0) > 0) {
    warnings.add(
      "print-settings",
      "Manual column page breaks are not exported.",
      source.name,
    );
  }
}

function exportWorksheetConditionalFormats(
  worksheet: ExcelWorksheet,
  source: Worksheet,
  warnings: WarningCollector,
): void {
  for (const rule of source.conditionalFormats ?? []) {
    const exported = exportConditionalFormatRule(rule, warnings, source.name);
    if (!exported) continue;
    const ref = rule.ranges.map((range) => rangeToA1(range)).join(" ");
    if (!ref) continue;
    worksheet.addConditionalFormatting({ ref, rules: [exported] });
  }
}

function tableBodyRows(
  sheet: Worksheet,
  table: SpreadsheetTable,
): ExcelJS.CellValue[][] {
  const firstRow = table.range.start.row + (table.hasHeaders ? 1 : 0);
  const lastRow = table.range.end.row - (table.showTotals ? 1 : 0);
  const rows: ExcelJS.CellValue[][] = [];
  for (let row = firstRow; row <= lastRow; row += 1) {
    const values: ExcelJS.CellValue[] = [];
    for (let col = table.range.start.col; col <= table.range.end.col; col += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      values.push(cell ? toExcelCellValue(cell) : null);
    }
    rows.push(values);
  }
  return rows;
}

function exportWorksheetTables(
  worksheet: ExcelWorksheet,
  source: Worksheet,
  tables: readonly SpreadsheetTable[],
  warnings: WarningCollector,
): void {
  for (const table of tables) {
    const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
    if (table.hasHeaders && !style.showHeaderRow) {
      warnings.add(
        "tables-and-filters",
        "Hidden table header rows are exported as visible headers.",
        source.name,
      );
    }
    if (table.columns.some((column) => column.calculatedFormula || column.calculatedFormulaOverrides)) {
      warnings.add(
        "tables-and-filters",
        "Calculated table-column metadata is exported as ordinary cell formulas.",
        source.name,
      );
    }
    if (table.filter && (
      Object.keys(table.filter.criteria).length > 0
      || table.filter.sort
    )) {
      warnings.add(
        "tables-and-filters",
        "Table filter criteria and sort state are exported as the current visible row state.",
        source.name,
      );
    }
    const columns = table.columns.map((column, index) => {
      const total = column.total;
      if (index === 0 && total && total.function !== "none") {
        warnings.add(
          "tables-and-filters",
          "A total function on the first table column remains as a cell formula only.",
          source.name,
        );
      }
      if (total?.customFormula) {
        warnings.add(
          "tables-and-filters",
          "Custom table total formulas remain cell formulas without table-total metadata.",
          source.name,
        );
      }
      return {
        name: column.name,
        filterButton: style.showFilterButtons,
        ...(table.showTotals && index === 0 ? { totalsRowLabel: "Total" } : {}),
        ...(table.showTotals && index > 0 && total && total.function !== "none"
          ? { totalsRowFunction: total.function }
          : {}),
      };
    });
    try {
      worksheet.addTable({
        name: table.name,
        ref: rangeToA1({ start: table.range.start, end: table.range.start }),
        headerRow: table.hasHeaders,
        totalsRow: table.showTotals === true,
        style: {
          theme: "TableStyleMedium2",
          showFirstColumn: style.firstColumn,
          showLastColumn: style.lastColumn,
          showRowStripes: style.bandedRows,
          showColumnStripes: style.bandedColumns,
        },
        columns,
        rows: tableBodyRows(source, table),
      });
    } catch {
      warnings.add(
        "tables-and-filters",
        "A table with unsupported bounds was exported as ordinary cells.",
        source.name,
      );
    }
  }
}

function exportNamedRanges(
  workbook: ExcelJS.Workbook,
  state: PersistedState,
  warnings: WarningCollector,
): void {
  for (const namedRange of Object.values(state.namedRanges ?? {})) {
    const sheet = state.sheets[namedRange.sheetId];
    if (!sheet || namedRange.source || getNamedRangeScope(namedRange).kind === "worksheet") {
      warnings.add(
        "named-ranges",
        "Generated, unresolved, or worksheet-scoped named ranges are not exported.",
      );
      continue;
    }
    const cellCount = (namedRange.end.row - namedRange.start.row + 1)
      * (namedRange.end.col - namedRange.start.col + 1);
    if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
      warnings.add(
        "named-ranges",
        "Very large named ranges are not exported by the current XLSX codec.",
      );
      continue;
    }
    workbook.definedNames.add(
      `${quoteExcelSheetName(sheet.name)}!${rangeToA1(namedRange, true)}`,
      namedRange.name,
    );
  }
}

function hasModelEntries(value: unknown): boolean {
  return isRecord(value) && Object.keys(value).length > 0;
}

function hasUnsupportedExcelPageSetup(pageSetup: Partial<ExcelPageSetup> | null | undefined): boolean {
  if (!pageSetup) return false;
  const fitWidth = pageSetup.fitToWidth ?? 1;
  const fitHeight = pageSetup.fitToHeight ?? 1;
  const unsupportedFit = pageSetup.fitToPage === true
    && !(
      (fitWidth === 1 && fitHeight === 0)
      || (fitWidth === 0 && fitHeight === 1)
      || (fitWidth === 1 && fitHeight === 1)
    );
  return unsupportedFit
    || (pageSetup.pageOrder !== undefined && pageSetup.pageOrder !== "downThenOver")
    || pageSetup.blackAndWhite === true
    || pageSetup.draft === true
    || (pageSetup.cellComments !== undefined && pageSetup.cellComments !== "None")
    || (pageSetup.errors !== undefined && pageSetup.errors !== "displayed")
    || pageSetup.horizontalCentered === true
    || pageSetup.verticalCentered === true;
}

function inspectWorksheetFeatures(
  worksheet: ExcelWorksheet,
  warnings: WarningCollector,
): void {
  if (worksheet.state !== "visible") {
    warnings.add("sheet-visibility", "Hidden worksheet state is not imported.", worksheet.name);
  }
  if (worksheet.autoFilter && !parseExcelAutoFilter(worksheet.autoFilter)) {
    warnings.add("tables-and-filters", "An unsupported filter range was not imported.", worksheet.name);
  }
  if (worksheet.getImages().length > 0 || worksheet.getBackgroundImageId()) {
    warnings.add("sheet-objects", "Worksheet images are not imported.", worksheet.name);
  }
  const internals = worksheet as ExcelWorksheet & {
    conditionalFormattings?: unknown[];
    dataValidations?: { model?: unknown };
    sheetProtection?: unknown;
  };
  if (hasModelEntries(internals.dataValidations?.model)) {
    warnings.add("data-validation", "Data validation is not imported yet.", worksheet.name);
  }
  if (internals.sheetProtection) {
    warnings.add("protection", "Worksheet protection is not imported by the ExcelJS codec.", worksheet.name);
  }
  if ((worksheet.columns ?? []).some((column) => (column.outlineLevel ?? 0) > 0)) {
    warnings.add("worksheet-groups", "Column groups are not imported.", worksheet.name);
  }
  let hasRowGroups = false;
  worksheet.eachRow((row) => {
    if ((row.outlineLevel ?? 0) > 0) hasRowGroups = true;
  });
  if (hasRowGroups) {
    warnings.add("worksheet-groups", "Row groups are not imported.", worksheet.name);
  }

  if (hasUnsupportedExcelPageSetup(worksheet.pageSetup)) {
    warnings.add(
      "print-settings",
      "Advanced Excel page-order, centering, rendering, or multi-page fit settings are not imported.",
      worksheet.name,
    );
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
    gridRows: Math.max(DEFAULT_ROWS, worksheet.rowCount),
    gridCols: Math.max(DEFAULT_COLS, worksheet.columnCount),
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
    printSettings: importWorksheetPrintSettings(worksheet, warnings),
  };

  const filterRange = parseExcelAutoFilter(worksheet.autoFilter);
  if (filterRange) {
    sheet.filters = {
      range: filterRange,
      criteria: {},
    };
  }
  const conditionalFormats = importConditionalFormats(worksheet, warnings);
  if (conditionalFormats) sheet.conditionalFormats = conditionalFormats;

  (worksheet.columns ?? []).forEach((column, index) => {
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
  const sheets: Record<string, Worksheet> = {};
  const sheetOrder: string[] = [];
  const tables: Record<string, SpreadsheetTable> = {};
  const sheetIdsByName = new Map<string, string>();
  let rows = DEFAULT_ROWS;
  let cols = DEFAULT_COLS;
  workbook.worksheets.forEach((worksheet, index) => {
    const sheetId = `sheet-${index + 1}`;
    const sheet = importWorksheet(worksheet, sheetId, warnings);
    sheets[sheetId] = sheet;
    sheetOrder.push(sheetId);
    sheetIdsByName.set(worksheet.name, sheetId);
    Object.assign(tables, importWorksheetTables(worksheet, sheetId, index, warnings));
    rows = Math.max(rows, worksheet.rowCount);
    cols = Math.max(cols, worksheet.columnCount);
  });
  const namedRanges = importNamedRanges(workbook, sheetIdsByName, warnings);

  return {
    state: {
      sheets,
      sheetOrder,
      config: { rows, cols },
      namedRanges,
      tables,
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
  if (Object.keys(state.pivotTables ?? {}).length > 0 || Object.keys(state.pivotSources ?? {}).length > 0) {
    warnings.add("pivot-tables", "PivotTables are exported as their materialized cells only.");
  }
  const sheetObjects = Object.values(state.sheetObjects ?? {});
  if (sheetObjects.some((object) => object.kind === "chart")) {
    warnings.add("charts", "Charts are not exported yet.");
  }
  if (sheetObjects.some((object) => object.kind !== "chart")) {
    warnings.add("sheet-objects", "Non-chart sheet objects are not exported yet.");
  }
  if ((state.customColors?.length ?? 0) > 0) {
    warnings.add("custom-colors", "The msheet custom-color palette is not exported.");
  }
  for (const sheet of Object.values(state.sheets)) {
    if (sheet.protection) {
      warnings.add(
        "protection",
        "Worksheet protection is not exported by the ExcelJS codec.",
        sheet.name,
      );
    }
    if (Object.values(sheet.cells).some((cell) => (
      cell.format?.locked !== undefined || cell.format?.hiddenFormula !== undefined
    ))) {
      warnings.add(
        "protection",
        "Cell lock and hidden-formula styles are not exported by the ExcelJS codec.",
        sheet.name,
      );
    }
    if (sheet.filters && (
      Object.keys(sheet.filters.criteria).length > 0
      || sheet.filters.sort
    )) {
      warnings.add(
        "tables-and-filters",
        "Filter criteria and sort state are exported as the current visible row state.",
        sheet.name,
      );
    }
  }
}

function exportWorksheet(
  workbook: ExcelJS.Workbook,
  source: Worksheet,
  tables: readonly SpreadsheetTable[],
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
      if (data.hyperlink) {
        warnings.add(
          "hyperlinks",
          "Durable hyperlinks are exported as plain cell content by the ExcelJS codec.",
          source.name,
        );
      }
      if (data.note) {
        warnings.add(
          "notes",
          "Durable cell note metadata is not exported by the ExcelJS codec; ordinary cell content is retained.",
          source.name,
        );
      }
      if (data.commentThread) {
        warnings.add(
          "notes",
          "Threaded comments are not exported by the ExcelJS codec; use the first-party codec to preserve them.",
          source.name,
        );
      }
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
  if (source.filters) worksheet.autoFilter = rangeToA1(source.filters.range);
  applyWorksheetPrintSettings(worksheet, source, warnings);
  exportWorksheetConditionalFormats(worksheet, source, warnings);
  exportWorksheetTables(worksheet, source, tables, warnings);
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
    exportWorksheet(
      workbook,
      sheet,
      Object.values(state.tables ?? {}).filter((table) => table.sheetId === sheetId),
      warnings,
    );
  }
  exportNamedRanges(workbook, state, warnings);

  const buffer = await workbook.xlsx.writeBuffer();
  const bytes = await repairExcelJsWorkbookXml(
    Uint8Array.from(buffer as unknown as Uint8Array),
  );
  return {
    bytes,
    warnings: warnings.toArray(),
  };
}
