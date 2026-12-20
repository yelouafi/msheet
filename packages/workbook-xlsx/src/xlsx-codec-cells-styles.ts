import {exportCellTextRuns} from "./xlsx-cell-text-runs";
import {getSerialEntryDateParts, parseTemporalInput, buildTimeSerial} from "@msheet/core/temporal";
import {normalizeBounds} from "@msheet/core/bounds";
import {translateFormulaReferences} from "@msheet/formula-language";
import {rewriteConditionalFormatConditionFormulas} from "@msheet/core/conditional-format-formulas";
import {importNumberFormat, exportNumberFormat} from "./xlsx-codec-number-formats";
import {colorSpecKey, type ColorSpec} from "@msheet/core/colors";
import type {DecodedXlsxCoreWorkbook, XlsxCoreConcreteStyleRecord} from "@msheet/xlsx";
import type {WorkbookCellSnapshot} from "@msheet/workbook-runtime";
import {
  createBorderEdgeKey,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  getCellBorderStyle,
  type BorderSide,
} from "@msheet/core/borders";
import { cellKey, colToLetter, parseKey } from "@msheet/core/cell-address";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { numericToApproxNumber } from "@msheet/core/numeric";
import type {
  BorderLineStyle,
  BorderStyle,
  CellData,
  CellFormat,
  ConcreteCellFormat,
  CellNote,
  CellValue,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  Worksheet,
} from "@msheet/core/types";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import { compileDisplayFormat, inferTemporalInputKindFromDisplayFormat, selectDisplayFormatSection } from "@msheet/formula";
import {normalizeCellCommentThread} from "@msheet/core/threaded-comments";
import type {XlsxBridgeDocument} from "./xlsx-bridge-document";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreBorderRecord,
  type XlsxCoreBorderSideRecord,
  type XlsxCoreCellRecord,
  type XlsxCoreCellValue,
  type XlsxCoreCommentPersonRecord,
  type XlsxCoreConditionalFormatCondition,
  type XlsxCoreConditionalFormatFormulaOperand,
  type XlsxCoreConditionalFormatIconSetThreshold,
  type XlsxCoreConditionalFormatOperand,
  type XlsxCoreConditionalFormatRuleRecord,
  type XlsxCoreConditionalFormatStop,
  type XlsxCoreDateSystem,
  type XlsxCoreNoteRecord,
  type XlsxCoreStyleRecord,
  type XlsxCoreThreadedCommentRecord,
} from "@msheet/xlsx";
import {
  DATE_1904_SERIAL_OFFSET,
  DAY_MILLISECONDS,
  EXCEL_COLUMN_CHARACTER_PIXELS,
  EXCEL_COLUMN_PADDING_PIXELS,
  EXCEL_EPOCH_MILLISECONDS,
  MAX_XLSX_COLUMNS,
  MAX_XLSX_NOTES_PER_SHEET,
  MAX_XLSX_ROWS,
  POINTS_TO_PIXELS,
  WarningBag,
  xlsxRuleFormulaAnchor,
} from "./xlsx-codec-shared";
function countFractionDigits(value: number): number {
  const text = Math.abs(value).toString().toLowerCase();
  if (text.includes("e-")) {
    const [mantissa, exponentText] = text.split("e-");
    return Math.min(15, Number(exponentText) + (mantissa?.split(".")[1]?.length ?? 0));
  }
  return Math.min(15, text.split(".")[1]?.length ?? 0);
}


function isKnownError(value: string): value is ErrorType {
  return (Object.values(ErrorType) as string[]).includes(value);
}


function isPercentFormat(format: string | undefined, value: number): boolean {
  if (!format) return false;
  const selected = selectDisplayFormatSection(compileDisplayFormat(format), value);
  return selected?.section.parts.some(part => part.kind === "number" && part.raw.includes("%")) ?? false;
}


export function normalizeExcelSerial(value: number, dateSystem: XlsxCoreDateSystem): number {
  return dateSystem === "1904" ? value + DATE_1904_SERIAL_OFFSET : value;
}


export function serialToIso(value: number): string {
  if (!isIsoRepresentableSerial(value)) throw new RangeError("Invalid time value");
  // Preserve the old host TimeClip precision; the epoch here only determines
  // truncation toward the Unix instant. Calendar fields always come from core.
  const milliseconds = Math.trunc(EXCEL_EPOCH_MILLISECONDS + value * DAY_MILLISECONDS) - EXCEL_EPOCH_MILLISECONDS;
  const wholeDay = Math.floor(milliseconds / DAY_MILLISECONDS);
  const {year, month, day} = getSerialEntryDateParts(wholeDay);
  const time = milliseconds - wholeDay * DAY_MILLISECONDS;
  const pad = (n: number, width = 2) => String(n).padStart(width, "0");
  const isoYear = year >= 0 && year <= 9999 ? pad(year, 4) : `${year < 0 ? "-" : "+"}${pad(Math.abs(year), 6)}`;
  return `${isoYear}-${pad(month)}-${pad(day)}T${pad(Math.floor(time / 3600000))}:${pad(Math.floor(time / 60000) % 60)}:${pad(Math.floor(time / 1000) % 60)}.${pad(time % 1000, 3)}Z`;
}


// ISO cell/cache dates arrive independently of the workbook's numeric date system.
// Parse fields before conversion so the fictitious February 29 is not normalized
// to March 1 by the host's Gregorian Date parser.
function isoToSerial(value: string): number {
  const match = value.match(/^(\d{4}-\d{2}-\d{2})(?:T(\d{2}):(\d{2}):(\d{2}(?:\.\d+)?)(?:Z|([+-])(\d{2}):(\d{2}))?)?$/);
  if (!match) return NaN;
  const date = parseTemporalInput(match[1], "en-US");
  const hours = Number(match[2] ?? 0), minutes = Number(match[3] ?? 0), seconds = Number(match[4] ?? 0);
  const offsetHours = Number(match[6] ?? 0), offsetMinutes = Number(match[7] ?? 0);
  if (!date || hours > 23 || minutes > 59 || seconds >= 60 || offsetHours > 14 || offsetMinutes > 59
    || offsetHours === 14 && offsetMinutes !== 0) return NaN;
  const offset = (match[5] === "-" ? -1 : 1) * (offsetHours * 60 + offsetMinutes);
  return date.serialNumber + buildTimeSerial(hours, minutes - offset, seconds);
}

function isIsoRepresentableSerial(value: number): boolean {
  const time = new Date(EXCEL_EPOCH_MILLISECONDS + value * DAY_MILLISECONDS).getTime();
  return !Number.isNaN(time);
}


export function excelColumnWidthToPixels(width: number): number {
  return Math.max(1, Math.round(width * EXCEL_COLUMN_CHARACTER_PIXELS + EXCEL_COLUMN_PADDING_PIXELS));
}


export function pixelsToExcelColumnWidth(width: number): number {
  return Math.max(1, (width - EXCEL_COLUMN_PADDING_PIXELS) / EXCEL_COLUMN_CHARACTER_PIXELS);
}


export function excelRowHeightToPixels(height: number): number {
  return Math.max(1, Math.round(height * POINTS_TO_PIXELS));
}


export function pixelsToExcelRowHeight(height: number): number {
  return Math.max(1, height / POINTS_TO_PIXELS);
}


export const AUTOMATIC_FONT_IMPORT_WARNING = "Excel automatic colors on separate fonts were imported as explicit black because the workbook has a text default; later default changes and computed HYPERLINK blue will not reach them.";
export const INHERITED_FONT_EXPORT_WARNING = "Inherited workbook text colors on separate ordinary fonts were exported as explicit copies of the same raw color specification; later default-spec changes will not reach them.";

export function hasSeparateFont(format: CellFormat): boolean {
  return Boolean(format.bold || format.italic || format.underline || format.strikethrough || format.fontFamily || format.fontSize !== undefined);
}

export function materializeInheritedFontColor(format: CellFormat, defaultTextColor: ColorSpec | undefined): CellFormat {
  return hasSeparateFont(format) && format.textColor === undefined && defaultTextColor !== undefined
    ? {...format, textColor: defaultTextColor} : format;
}

/** Interpret full-font source semantics only at the workbook boundary. */
export function applyImportedAutomaticFontColors(decoded: DecodedXlsxCoreWorkbook, document: XlsxBridgeDocument, warnings: WarningBag): void {
  const automaticStyles = new Set(decoded.automaticFontStyleIndexes);
  if (!automaticStyles.size) return;
  decoded.workbook.sheets.forEach((source, index) => {
    const sheet = document.sheets[document.sheetOrder[index]];
    for (const cell of source.cells) {
      if (!automaticStyles.has(cell.styleIndex ?? 0)) continue;
      const link = source.hyperlinks?.some(({range}) => cell.row >= range.start.row && cell.row <= range.end.row && cell.col >= range.start.col && cell.col <= range.end.col);
      if (link) {
        warnings.add("hyperlinks", "Colorless hyperlink fonts retain the supported hyperlink presentation; Excel named hyperlink styles are not preserved.");
      } else if (decoded.workbook.defaultFontColor !== undefined) {
        const key = cellKey(cell.row, cell.col), data = sheet.cells[key] ?? {input: "", value: null};
        sheet.cells[key] = {...data, format: {...data.format, textColor: "#000000"}};
        warnings.add("unsupported-cell-style", AUTOMATIC_FONT_IMPORT_WARNING);
      }
    }
  });
}

export function coreStyleToCellFormat(style: XlsxCoreStyleRecord): CellFormat | undefined {
  const format: CellFormat = {};
  const font = style.font;
  if (font?.bold) format.bold = true;
  if (font?.italic) format.italic = true;
  if (font?.underline) format.underline = true;
  if (font?.strikethrough) format.strikethrough = true;
  if (font?.family) format.fontFamily = font.family;
  if (font?.size !== undefined) format.fontSize = font.size;
  if (font?.color) format.textColor = font.color;
  if (style.fillColor) format.bgColor = style.fillColor;
  if (style.alignment?.horizontal) format.align = style.alignment.horizontal === "centerContinuous" ? "centerAcrossSelection" : style.alignment.horizontal;
  if (style.alignment?.vertical) format.verticalAlign = style.alignment.vertical;
  if (style.alignment?.wrapText) format.wrapStyle = "wrap";
  if (style.alignment?.indent !== undefined) format.indent = style.alignment.indent;
  if (style.numberFormat && style.numberFormat !== "General") {
    format.displayFormat = importNumberFormat(style.numberFormat, style.numberFormatId);
  }
  if (style.protection) {
    format.locked = style.protection.locked;
    format.hiddenFormula = style.protection.hiddenFormula;
  }
  return Object.keys(format).length > 0 ? format : undefined;
}


function coreDifferentialStyleToCellFormat(
  style: XlsxCoreConcreteStyleRecord | undefined,
  warnings: WarningBag,
  sheetName: string,
): ConcreteCellFormat {
  if (!style) return {};
  const format: ConcreteCellFormat = {};
  const font = style.font;
  if (font?.bold !== undefined) format.bold = font.bold;
  if (font?.italic !== undefined) format.italic = font.italic;
  if (font?.underline !== undefined) format.underline = font.underline;
  if (font?.strikethrough !== undefined) format.strikethrough = font.strikethrough;
  if (font?.family) format.fontFamily = font.family;
  if (font?.size !== undefined) format.fontSize = font.size;
  if (font?.color) format.textColor = font.color;
  if (style.fillColor) format.bgColor = style.fillColor;
  if (style.alignment?.horizontal === "centerContinuous") {
    warnings.add("conditional-formats", "Conditional-format centerContinuous alignment is approximated by dropping the alignment.", sheetName);
  } else if (style.alignment?.horizontal) format.align = style.alignment.horizontal;
  if (style.alignment?.vertical) format.verticalAlign = style.alignment.vertical;
  if (style.alignment?.wrapText !== undefined) {
    format.wrapStyle = style.alignment.wrapText ? "wrap" : "overflow";
  }
  if (style.alignment?.indent !== undefined) format.indent = style.alignment.indent;
  if (style.numberFormat && style.numberFormat !== "General") {
    format.displayFormat = importNumberFormat(style.numberFormat, style.numberFormatId);
  }
  if (style.border) {
    warnings.add(
      "conditional-formats",
      "Conditional-format borders are retained by the OOXML layer but are not applied by msheet yet.",
      sheetName,
    );
  }
  return format;
}


function coreConditionalOperandToState(
  operand: XlsxCoreConditionalFormatOperand,
): ConditionalFormatNumberOperand {
  return typeof operand === "number"
    ? operand
    : {
        kind: "formula",
        formula: operand.expression.startsWith("=")
          ? operand.expression
          : `=${operand.expression}`,
      };
}


function coreConditionalTextOperandToState(
  operand: string | XlsxCoreConditionalFormatFormulaOperand,
): ConditionalFormatTextOperand {
  return typeof operand === "string"
    ? operand
    : {
        kind: "formula",
        formula: operand.expression.startsWith("=")
          ? operand.expression
          : `=${operand.expression}`,
      };
}


function coreConditionalStopToState(
  stop: XlsxCoreConditionalFormatStop,
): ConditionalFormatColorScaleStop {
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return { type: stop.type };
    case "number":
    case "percent":
    case "percentile":
      return { type: stop.type, value: stop.value };
    case "formula":
      return {
        type: "formula",
        value: {
          kind: "formula",
          formula: stop.expression.startsWith("=")
            ? stop.expression
            : `=${stop.expression}`,
        },
      };
  }
}

function coreConditionalIconSetThresholdToState(
  threshold: XlsxCoreConditionalFormatIconSetThreshold,
): ConditionalFormatIconSetThreshold {
  const inclusive = threshold.inclusive ? {} : { inclusive: false as const };
  if (threshold.type === "formula") {
    return {
      type: "formula",
      value: {
        kind: "formula",
        formula: threshold.expression.startsWith("=")
          ? threshold.expression
          : `=${threshold.expression}`,
      },
      ...inclusive,
    };
  }
  return {
    type: threshold.type,
    value: coreConditionalOperandToState(threshold.value),
    ...inclusive,
  };
}


function coreConditionalConditionToState(
  condition: XlsxCoreConditionalFormatCondition,
): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue":
      return condition.operator === "between" || condition.operator === "notBetween"
        ? {
            type: "cellValue",
            operator: condition.operator,
            value: coreConditionalOperandToState(condition.value),
            value2: coreConditionalOperandToState(condition.value2),
          }
        : {
            type: "cellValue",
            operator: condition.operator,
            value: coreConditionalOperandToState(condition.value),
          };
    case "formula":
      return {
        type: "formula",
        formula: condition.expression.startsWith("=")
          ? condition.expression
          : `=${condition.expression}`,
      };
    case "text":
      return {
        ...condition,
        value: coreConditionalTextOperandToState(condition.value),
      };
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return { ...condition };
    case "relativeDate":
      return { type: "date", operator: condition.operator };
    case "date":
      return {
        type: "date",
        operator: condition.operator,
        value: coreConditionalOperandToState(condition.value),
      };
    case "colorScale":
      return {
        type: "colorScale",
        minColor: condition.minColor,
        min: coreConditionalStopToState(condition.min),
        ...(condition.midColor && condition.mid
          ? {
              midColor: condition.midColor,
              mid: coreConditionalStopToState(condition.mid),
            }
          : {}),
        maxColor: condition.maxColor,
        max: coreConditionalStopToState(condition.max),
      };
    case "dataBar": {
      const min = coreConditionalStopToState(condition.min);
      const max = coreConditionalStopToState(condition.max);
      if (min.type === "mid" || max.type === "mid") {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          "A data-bar conditional format contains an invalid middle stop.",
        );
      }
      return {
        type: "dataBar",
        color: condition.color,
        ...(condition.negativeColor ? { negativeColor: condition.negativeColor } : {}),
        ...(condition.axisColor ? { axisColor: condition.axisColor } : {}),
        min: min as ConditionalFormatDataBarStop,
        max: max as ConditionalFormatDataBarStop,
        showValue: condition.showValue,
      };
    }
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [
          coreConditionalIconSetThresholdToState(condition.thresholds[0]),
          coreConditionalIconSetThresholdToState(condition.thresholds[1]),
        ],
        ...(condition.reverse ? { reverse: true } : {}),
        ...(condition.showValue ? {} : { showValue: false }),
      };
  }
}


export function coreConditionalFormatsToState(
  rules: readonly XlsxCoreConditionalFormatRuleRecord[],
  differentialStyles: readonly XlsxCoreConcreteStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
): ConditionalFormatRule[] | undefined {
  if (rules.length === 0) return undefined;
  const mapped = rules.map((rule, index): ConditionalFormatRule => ({
    id: `xlsx-cf-${index + 1}`,
    ranges: rule.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
    formulaAnchor: xlsxRuleFormulaAnchor(rule.ranges),
    priority: rule.priority,
    ...(rule.stopIfTrue ? { stopIfTrue: true } : {}),
    condition: coreConditionalConditionToState(rule.condition),
    format: coreDifferentialStyleToCellFormat(
      rule.differentialStyleIndex === undefined
        ? undefined
        : differentialStyles[rule.differentialStyleIndex],
      warnings,
      sheetName,
    ),
  }));
  return normalizeConditionalFormatRules(mapped);
}


export function applyCoreNotesToState(
  records: readonly XlsxCoreNoteRecord[],
  sheet: Worksheet,
): void {
  for (const record of records) {
    const key = cellKey(record.row, record.col);
    const existing = sheet.cells[key];
    const note: CellNote = { author: record.author, text: record.text };
    sheet.cells[key] = {
      ...(existing ?? { input: "", value: null }),
      note,
    };
  }
}


export function applyCoreThreadedCommentsToState(
  records: readonly XlsxCoreThreadedCommentRecord[],
  persons: readonly XlsxCoreCommentPersonRecord[],
  sheet: Worksheet,
): void {
  const recordsByCell = new Map<string, XlsxCoreThreadedCommentRecord[]>();
  for (const record of records) {
    const key = cellKey(record.row, record.col);
    const cellRecords = recordsByCell.get(key) ?? [];
    cellRecords.push(record);
    recordsByCell.set(key, cellRecords);
  }
  for (const [key, cellRecords] of recordsByCell) {
    const usedPersonIds = new Set<string>();
    for (const record of cellRecords) {
      usedPersonIds.add(record.personId);
      for (const mention of record.mentions ?? []) usedPersonIds.add(mention.personId);
    }
    const commentThread = normalizeCellCommentThread({
      persons: persons.filter((person) => usedPersonIds.has(person.id)),
      comments: cellRecords.map((record) => ({
        id: record.id,
        ...(record.parentId ? { parentId: record.parentId } : {}),
        personId: record.personId,
        createdAt: record.createdAt,
        text: record.text,
        ...(record.done !== undefined ? { done: record.done } : {}),
        ...(record.mentions ? {
          mentions: record.mentions.map((mention) => ({ ...mention })),
        } : {}),
      })),
    });
    if (!commentThread) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "A threaded comment could not be represented by the durable workbook model.",
      );
    }
    const existing = sheet.cells[key];
    sheet.cells[key] = {
      ...(existing ?? { input: "", value: null }),
      commentThread,
    };
  }
}


export function coreValueToCellValue(
  value: XlsxCoreCellValue | undefined,
  warnings: WarningBag,
  sheetName: string,
  dateSystem: XlsxCoreDateSystem,
  temporal: boolean,
): CellValue {
  if (!value) return null;
  switch (value.kind) {
    case "string":
      return value.value;
    case "number":
      return {
        kind: "number",
        value: temporal ? normalizeExcelSerial(value.value, dateSystem) : value.value,
      };
    case "boolean":
      return value.value;
    case "date": {
      return {kind: "number", value: isoToSerial(value.value)};
    }
    case "error":
      if (isKnownError(value.value)) return new SpreadsheetError(value.value);
      warnings.add(
        "formula-result",
        "An unsupported Excel error value was imported as text.",
        sheetName,
      );
      return value.value;
  }
}


export function coreCellToCellData(
  cell: XlsxCoreCellRecord,
  warnings: WarningBag,
  sheetName: string,
  style: XlsxCoreStyleRecord,
  dateSystem: XlsxCoreDateSystem,
): CellData | null {
  const rawNumber = cell.value?.kind === "number" ? cell.value.value : undefined;
  const inferredTemporalKind = rawNumber === undefined
    ? undefined
    : inferTemporalInputKindFromDisplayFormat(importNumberFormat(style.numberFormat, style.numberFormatId), rawNumber);
  // Date-system epochs apply to calendar dates, not time-only fractions.
  const hasCalendarDate = inferredTemporalKind === "date" || inferredTemporalKind === "date-time";
  const temporalKind = inferredTemporalKind !== undefined
    && rawNumber !== undefined
    && isIsoRepresentableSerial(hasCalendarDate ? normalizeExcelSerial(rawNumber, dateSystem) : rawNumber)
    ? inferredTemporalKind
    : undefined;
  const value = coreValueToCellValue(
    cell.value,
    warnings,
    sheetName,
    dateSystem,
    temporalKind !== undefined && hasCalendarDate,
  );
  const format = coreStyleToCellFormat(style);
  if (cell.formula) {
    if (cell.formula.kind === "data-table") {
      warnings.add(
        "formula-result",
        "Excel data-table formulas are imported as cached values.",
        sheetName,
      );
      return coreLiteralToCellData(cell.value, value, format, temporalKind);
    }
    if (cell.formula.expression === null) {
      const literal = coreLiteralToCellData(cell.value, value, format, temporalKind);
      return literal;
    }
    return {
      input: `=${cell.formula.expression}`,
      value,
      source: { kind: "formula" },
      ...(format ? { format } : {}),
    };
  }
  return coreLiteralToCellData(cell.value, value, format, temporalKind);
}


function coreLiteralToCellData(
  sourceValue: XlsxCoreCellValue | undefined,
  value: CellValue,
  format: CellFormat | undefined,
  temporalKind: "date" | "time" | "date-time" | undefined,
): CellData | null {
  if (!sourceValue) return format ? { input: "", value: null, format } : null;
  switch (sourceValue.kind) {
    case "string":
      return {
        input: sourceValue.value,
        value,
        source: { kind: "text" },
        ...(format ? { format } : {}),
      };
    case "number": {
      if (temporalKind && value && typeof value === "object" && "kind" in value) {
        return {
          input: serialToIso(value.value),
          value,
          source: { kind: "temporal", temporalKind },
          ...(format ? { format } : {}),
        };
      }
      const percent = isPercentFormat(format?.displayFormat, sourceValue.value);
      return {
        input: String(sourceValue.value),
        value,
        source: {
          kind: "number",
          fractionDigits: countFractionDigits(percent ? sourceValue.value * 100 : sourceValue.value),
          isPercent: percent,
        },
        ...(format ? { format } : {}),
      };
    }
    case "boolean":
      return {
        input: sourceValue.value ? "TRUE" : "FALSE",
        value,
        source: { kind: "boolean" },
        ...(format ? { format } : {}),
      };
    case "date": {
      const time = new Date(sourceValue.value);
      const temporalKind = time.getUTCHours() === 0
        && time.getUTCMinutes() === 0
        && time.getUTCSeconds() === 0
        && time.getUTCMilliseconds() === 0
        ? "date"
        : "date-time";
      return {
        input: sourceValue.value,
        value,
        source: { kind: "temporal", temporalKind },
        ...(format ? { format } : {}),
      };
    }
    case "error":
      return { input: sourceValue.value, value, ...(format ? { format } : {}) };
  }
}


function excelBorderStyleToMsheet(style: string): {
  lineStyle: BorderLineStyle;
  width: number;
} {
  if (style === "dotted" || style === "hair") return { lineStyle: "dotted", width: 1 };
  if (style === "dashed" || style === "mediumDashed") {
    return { lineStyle: "dashed", width: style === "mediumDashed" ? 2 : 1 };
  }
  if (style === "double") return { lineStyle: "double", width: 2 };
  return {
    lineStyle: "solid",
    width: style === "medium" || style === "mediumDashDot" || style === "mediumDashDotDot"
      ? 2
      : style === "thick" ? 3 : 1,
  };
}


function importBorderSide(
  sheet: Worksheet,
  row: number,
  col: number,
  side: BorderSide,
  source: XlsxCoreBorderSideRecord | undefined,
  order: number,
): void {
  if (!source) return;
  const ref = getCellBorderEdgeRef(row, col, side);
  const key = createBorderEdgeKey(ref.axis, ref.line, ref.offset);
  const owner = getBorderEdgeOwnerForSide(side);
  const edge = sheet.borderEdges[key] ?? {};
  edge[owner] = {
    order,
    style: {
      color: source.color ?? "#111827",
      ...excelBorderStyleToMsheet(source.style),
    },
  };
  sheet.borderEdges[key] = edge;
}


export function importCellBorders(
  sheet: Worksheet,
  cell: XlsxCoreCellRecord,
  border: XlsxCoreBorderRecord | undefined,
  order: number,
): void {
  if (!border) return;
  importBorderSide(sheet, cell.row, cell.col, "top", border.top, order);
  importBorderSide(sheet, cell.row, cell.col, "right", border.right, order);
  importBorderSide(sheet, cell.row, cell.col, "bottom", border.bottom, order);
  importBorderSide(sheet, cell.row, cell.col, "left", border.left, order);
}


export function cellValueToCore(value: CellValue | WorkbookCellSnapshot["value"]): XlsxCoreCellValue | undefined {
  if (value === null) return undefined;
  if (typeof value === "string") return { kind: "string", value };
  if (typeof value === "boolean") return { kind: "boolean", value };
  if ("kind" in value && value.kind === "error") return { kind: "error", value: value.type };
  if (isError(value)) return { kind: "error", value: value.type };
  return { kind: "number", value: numericToApproxNumber(value) };
}

function msheetBorderStyleToCore(style: BorderStyle): XlsxCoreBorderSideRecord {
  const coreStyle = style.lineStyle === "dotted"
    ? "dotted"
    : style.lineStyle === "dashed"
      ? style.width >= 2 ? "mediumDashed" : "dashed"
      : style.lineStyle === "double"
        ? "double"
        : style.width >= 3 ? "thick" : style.width >= 2 ? "medium" : "thin";
  return { style: coreStyle, color: style.color };
}


export function exportCellBorder(sheet: Worksheet, row: number, col: number): XlsxCoreBorderRecord | undefined {
  const top = getCellBorderStyle(sheet.borderEdges, row, col, "top");
  const right = getCellBorderStyle(sheet.borderEdges, row, col, "right");
  const bottom = getCellBorderStyle(sheet.borderEdges, row, col, "bottom");
  const left = getCellBorderStyle(sheet.borderEdges, row, col, "left");
  if (!top && !right && !bottom && !left) return undefined;
  return {
    ...(top ? { top: msheetBorderStyleToCore(top) } : {}),
    ...(right ? { right: msheetBorderStyleToCore(right) } : {}),
    ...(bottom ? { bottom: msheetBorderStyleToCore(bottom) } : {}),
    ...(left ? { left: msheetBorderStyleToCore(left) } : {}),
  };
}


export function cellToCoreStyle(
  cell: CellData | undefined,
  border: XlsxCoreBorderRecord | undefined,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreStyleRecord {
  const format = cell?.format;
  const font = format && (
    format.bold
    || format.italic
    || format.underline
    || format.strikethrough
    || format.fontFamily
    || format.fontSize !== undefined
    || format.textColor
  ) ? {
      ...(format.bold ? { bold: true } : {}),
      ...(format.italic ? { italic: true } : {}),
      ...(format.underline ? { underline: true } : {}),
      ...(format.strikethrough ? { strikethrough: true } : {}),
      ...(format.fontFamily ? { family: format.fontFamily } : {}),
      ...(format.fontSize !== undefined ? { size: format.fontSize } : {}),
      ...(format.textColor ? { color: format.textColor } : {}),
    } : undefined;
  const alignment = format && (
    format.align
    || format.verticalAlign
    || format.wrapStyle === "wrap"
    || format.indent !== undefined
  ) ? {
      ...(format.align ? { horizontal: format.align === "centerAcrossSelection" ? "centerContinuous" as const : format.align } : {}),
      ...(format.verticalAlign ? { vertical: format.verticalAlign } : {}),
      ...(format.wrapStyle === "wrap" ? { wrapText: true } : {}),
      ...(format.indent !== undefined ? { indent: format.indent } : {}),
    } : undefined;
  if (format?.wrapStyle === "clip") {
    warnings.add(
      "unsupported-cell-style",
      "Clip text behavior is exported as ordinary unwrapped text.",
      sheetName,
    );
  }
  if (format?.dataBar) {
    warnings.add(
      "conditional-formats",
      "Resolved data-bar presentation is not exported as an XLSX conditional format.",
      sheetName,
    );
  }
  const numberFormat = format?.displayFormat;
  const protection = format && (
    format.locked !== undefined
    || format.hiddenFormula !== undefined
  ) ? {
      locked: format.locked !== false,
      hiddenFormula: format.hiddenFormula === true,
    } : undefined;
  return {
    ...exportNumberFormat(numberFormat),
    ...(font ? { font } : {}),
    ...(format?.bgColor ? { fillColor: format.bgColor } : {}),
    ...(alignment ? { alignment } : {}),
    ...(border ? { border } : {}),
    ...(protection ? { protection } : {}),
  };
}


export class CoreStyleRegistry {
  readonly styles: XlsxCoreStyleRecord[] = [{}];
  private readonly indexByKey = new Map([[JSON.stringify({}), 0]]);

  add(style: XlsxCoreStyleRecord): number {
    const key = JSON.stringify(style, (key, item) => (key === "color" || key === "fillColor") && item !== undefined ? colorSpecKey(item) : item);
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) return existing;
    const index = this.styles.length;
    this.styles.push(style);
    this.indexByKey.set(key, index);
    return index;
  }
}


export class CoreDifferentialStyleRegistry {
  readonly styles: XlsxCoreConcreteStyleRecord[] = [];
  private readonly indexByKey = new Map<string, number>();

  add(style: XlsxCoreConcreteStyleRecord): number | undefined {
    if (Object.keys(style).length === 0) return undefined;
    const key = JSON.stringify(style);
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) return existing;
    const index = this.styles.length;
    this.styles.push(style);
    this.indexByKey.set(key, index);
    return index;
  }

  addRequired(style: XlsxCoreConcreteStyleRecord): number {
    const key = JSON.stringify(style);
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) return existing;
    const index = this.styles.length;
    this.styles.push(style);
    this.indexByKey.set(key, index);
    return index;
  }
}


function conditionalFormatStyleToCore(
  format: ConcreteCellFormat,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreConcreteStyleRecord {
  const hasFont = format.bold !== undefined
    || format.italic !== undefined
    || format.underline !== undefined
    || format.strikethrough !== undefined
    || !!format.fontFamily
    || format.fontSize !== undefined
    || !!format.textColor;
  const font = hasFont
    ? {
        ...(format.bold !== undefined ? { bold: format.bold } : {}),
        ...(format.italic !== undefined ? { italic: format.italic } : {}),
        ...(format.underline !== undefined ? { underline: format.underline } : {}),
        ...(format.strikethrough !== undefined
          ? { strikethrough: format.strikethrough }
          : {}),
        ...(format.fontFamily ? { family: format.fontFamily } : {}),
        ...(format.fontSize !== undefined ? { size: format.fontSize } : {}),
        ...(format.textColor ? { color: format.textColor } : {}),
      }
    : undefined;
  const hasAlignment = !!format.align
    || !!format.verticalAlign
    || format.wrapStyle !== undefined
    || format.indent !== undefined;
  const alignment = hasAlignment
    ? {
        ...(format.align ? { horizontal: format.align === "centerAcrossSelection" ? "centerContinuous" as const : format.align } : {}),
        ...(format.verticalAlign ? { vertical: format.verticalAlign } : {}),
        ...(format.wrapStyle !== undefined
          ? { wrapText: format.wrapStyle === "wrap" }
          : {}),
        ...(format.indent !== undefined ? { indent: format.indent } : {}),
      }
    : undefined;
  if (format.wrapStyle === "clip") {
    warnings.add(
      "conditional-formats",
      "Conditional-format clip wrapping is exported as ordinary unwrapped text.",
      sheetName,
    );
  }
  if (format.dataBar) {
    warnings.add(
      "conditional-formats",
      "Resolved data-bar presentation is not exported as differential formatting.",
      sheetName,
    );
  }
  if (format.iconSet) {
    warnings.add(
      "conditional-formats",
      "Resolved icon-set presentation is not exported as differential formatting.",
      sheetName,
    );
  }
  return {
    ...exportNumberFormat(format.displayFormat),
    ...(font ? { font } : {}),
    ...(format.bgColor ? { fillColor: format.bgColor } : {}),
    ...(alignment ? { alignment } : {}),
  };
}


function stateConditionalOperandToCore(
  operand: ConditionalFormatNumberOperand,
): XlsxCoreConditionalFormatOperand {
  return typeof operand === "number"
    ? operand
    : { kind: "formula", expression: operand.formula.replace(/^=/, "") };
}


function stateConditionalTextOperandToCore(
  operand: ConditionalFormatTextOperand,
): string | XlsxCoreConditionalFormatFormulaOperand {
  return typeof operand === "string"
    ? operand
    : { kind: "formula", expression: operand.formula.replace(/^=/, "") };
}


function stateConditionalStopToCore(
  stop: ConditionalFormatColorScaleStop,
): XlsxCoreConditionalFormatStop {
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return { type: stop.type };
    case "number":
    case "percent":
    case "percentile":
      return { type: stop.type, value: stop.value };
    case "formula":
      return {
        type: "formula",
        expression: stop.value.formula.replace(/^=/, ""),
      };
  }
}

function stateConditionalIconSetThresholdToCore(
  threshold: ConditionalFormatIconSetThreshold,
): XlsxCoreConditionalFormatIconSetThreshold {
  const inclusive = threshold.inclusive !== false;
  return threshold.type === "formula"
    ? {
        type: "formula",
        expression: threshold.value.formula.replace(/^=/, ""),
        inclusive,
      }
    : {
        type: threshold.type,
        value: stateConditionalOperandToCore(threshold.value),
        inclusive,
      };
}


const CONDITIONAL_FORMULA_NORMALIZATION_WARNING =
  "Conditional formats without a matching standard XLSX rule type are exported as equivalent formula rules.";


function stateConditionalConditionToCore(
  condition: ConditionalFormatCondition,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreConditionalFormatCondition | null {
  switch (condition.type) {
    case "cellValue":
      return condition.operator === "between" || condition.operator === "notBetween"
        ? {
            type: "cellValue",
            operator: condition.operator,
            value: stateConditionalOperandToCore(condition.value),
            value2: stateConditionalOperandToCore(condition.value2),
          }
        : {
            type: "cellValue",
            operator: condition.operator,
            value: stateConditionalOperandToCore(condition.value),
          };
    case "formula":
      return { type: "formula", expression: condition.formula.replace(/^=/, "") };
    case "text":
      if (typeof condition.value !== "string") {
        warnings.add(
          "conditional-formats",
          CONDITIONAL_FORMULA_NORMALIZATION_WARNING,
          sheetName,
        );
      }
      return {
        type: "text",
        operator: condition.operator,
        value: stateConditionalTextOperandToCore(condition.value),
      };
    case "blank":
    case "error":
    case "duplicateValues":
    case "rankedValues":
    case "averageValues":
      return { ...condition };
    case "date":
      if (!("value" in condition)) {
        return {
          type: "relativeDate",
          operator: condition.operator,
        };
      }
      warnings.add(
        "conditional-formats",
        CONDITIONAL_FORMULA_NORMALIZATION_WARNING,
        sheetName,
      );
      return {
        type: "date",
        operator: condition.operator,
        value: stateConditionalOperandToCore(condition.value),
      };
    case "colorScale":
      return {
        type: "colorScale",
        minColor: condition.minColor,
        min: stateConditionalStopToCore(condition.min ?? { type: "min" }),
        ...(condition.midColor
          ? {
              midColor: condition.midColor,
              mid: stateConditionalStopToCore(condition.mid ?? { type: "mid" }),
            }
          : {}),
        maxColor: condition.maxColor,
        max: stateConditionalStopToCore(condition.max ?? { type: "max" }),
      };
    case "dataBar": {
      const min = stateConditionalStopToCore(condition.min ?? { type: "min" });
      const max = stateConditionalStopToCore(condition.max ?? { type: "max" });
      if (min.type === "mid" || max.type === "mid") {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          "A data-bar conditional format contains an invalid middle stop.",
        );
      }
      return {
        type: "dataBar",
        color: condition.color,
        ...(condition.negativeColor || condition.axisColor
          ? {
              negativeColor: condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR,
              axisColor: condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR,
            }
          : {}),
        min,
        max,
        showValue: condition.showValue !== false,
      };
    }
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [
          stateConditionalIconSetThresholdToCore(condition.thresholds[0]),
          stateConditionalIconSetThresholdToCore(condition.thresholds[1]),
        ],
        reverse: condition.reverse === true,
        showValue: condition.showValue !== false,
      };
  }
}


export function stateConditionalFormatsToCore(
  sheet: Worksheet,
  warnings: WarningBag,
  styleRegistry: CoreDifferentialStyleRegistry,
): XlsxCoreConditionalFormatRuleRecord[] {
  const ordered = (sheet.conditionalFormats ?? [])
    .map((rule, sourceIndex) => ({ rule, sourceIndex }))
    .sort((left, right) => (
      left.rule.priority - right.rule.priority
      || left.sourceIndex - right.sourceIndex
    ));
  const result: XlsxCoreConditionalFormatRuleRecord[] = [];
  for (const { rule } of ordered) {
    if (rule.scope) {
      warnings.add(
        "conditional-formats",
        "Pivot-scoped conditional formats are exported as ordinary range rules.",
        sheet.name,
      );
    }
    if (rule.ranges.length === 0) {
      warnings.add(
        "conditional-formats",
        "A conditional format without concrete worksheet ranges was not exported.",
        sheet.name,
      );
      continue;
    }
    // XLSX has no independent formula anchor: Excel uses the bounding-box
    // top-left of all areas. Translate every formula slot without splitting aggregate
    // populations. Domain loss cannot be undone by later caller translation.
    const start = xlsxRuleFormulaAnchor(rule.ranges)!;
    const anchor = rule.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft;
    let reversible = true;
    const rebased = rewriteConditionalFormatConditionFormulas(rule.condition, formula => {
      const translated = translateFormulaReferences(formula, start.row - anchor.row, start.col - anchor.col);
      const restored = translateFormulaReferences(translated, anchor.row - start.row, anchor.col - start.col);
      // Translation normalizes reference spelling to uppercase, preserving all
      // other text. Case alone does not mean a reference left the worksheet.
      if (restored.toUpperCase() !== formula.toUpperCase()) reversible = false;
      return translated;
    });
    if (!reversible) warnings.add("conditional-formats",
      "Conditional-format formulas lose references when rebased to the XLSX bounding-box anchor; caller-specific results may change. Save as .msheet to preserve these references.",
      sheet.name);
    const condition = stateConditionalConditionToCore(rebased, warnings, sheet.name);
    if (!condition) continue;
    const differentialStyleIndex = styleRegistry.add(
      conditionalFormatStyleToCore(rule.format, warnings, sheet.name),
    );
    result.push({
      ranges: rule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      priority: result.length + 1,
      stopIfTrue: rule.stopIfTrue === true,
      ...(differentialStyleIndex !== undefined ? { differentialStyleIndex } : {}),
      condition,
    });
  }
  return result;
}


export function stateCellToCore(
  cell: CellData,
  row: number,
  col: number,
  styleIndex: number,
  font?: XlsxCoreStyleRecord["font"],
  defaultFontColor?: ColorSpec,
): XlsxCoreCellRecord | null {
  const value = cellValueToCore(cell.value);
  if (cell.spill?.kind === "child") {
    if (!value && styleIndex === 0) return null;
    return {
      row,
      col,
      ...(value ? { value } : {}),
      ...(styleIndex > 0 ? { styleIndex } : {}),
    };
  }
  const trimmedInput = cell.input.trimStart();
  const isFormula = cell.source?.kind === "formula"
    || cell.source === undefined && trimmedInput.startsWith("=");
  if (isFormula) {
    if (!trimmedInput.startsWith("=")) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Formula cell ${cellReferenceForMessage(row, col)} has no formula expression.`,
      );
    }
    return {
      row,
      col,
      ...(value ? { value } : {}),
      formula: {
        kind: "dynamic-array",
        expression: trimmedInput.slice(1),
        reference: cell.spill?.kind === "anchor"
          ? spillReference(row, col, cell.spill.width, cell.spill.height)
          : spillReference(row, col, 1, 1),
      },
      ...(styleIndex > 0 ? { styleIndex } : {}),
    };
  }
  if (cell.spill?.kind === "anchor") {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Spill anchor ${cellReferenceForMessage(row, col)} has no formula expression.`,
    );
  }
  if (!value && styleIndex === 0 && cell.format === undefined) return null;
  return {
    row,
    col,
    ...(value ? {value: value.kind === "string" && cell.richText
      ? {...value, runs: exportCellTextRuns(cell.richText, font, defaultFontColor)} : value} : {}),
    ...(styleIndex > 0 ? { styleIndex } : {}),
  };
}


function spillReference(
  row: number,
  col: number,
  width: number,
  height: number,
): string {
  const endRow = row + height - 1;
  const endCol = col + width - 1;
  if (
    !Number.isInteger(width)
    || !Number.isInteger(height)
    || width < 1
    || height < 1
    || row < 0
    || col < 0
    || endRow >= MAX_XLSX_ROWS
    || endCol >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Spill anchor ${cellReferenceForMessage(row, col)} has an invalid projected range.`,
    );
  }
  const start = `${colToLetter(col)}${row + 1}`;
  const end = `${colToLetter(endCol)}${endRow + 1}`;
  return start === end ? start : `${start}:${end}`;
}


export function cellReferenceForMessage(row: number, col: number): string {
  return `row ${row + 1}, column ${col + 1}`;
}


export function addUnsupportedExportWarnings(
  state: XlsxBridgeDocument,
  warnings: WarningBag,
): void {
  for (const object of Object.values(state.sheetObjects ?? {})) {
    if (object.kind === "slicer") {
      warnings.add(
        "sheet-objects",
        "Pivot slicers are not exported by the XLSX codec yet.",
        state.sheets[object.sheetId]?.name,
      );
    }
  }
}


export function stateNotesToCore(sheet: Worksheet): XlsxCoreNoteRecord[] {
  const result = Object.entries(sheet.cells).flatMap(([key, cell]) => {
    if (!cell.note) return [];
    const coord = parseKey(key);
    if (
      !Number.isInteger(coord.row)
      || !Number.isInteger(coord.col)
      || coord.row < 0
      || coord.col < 0
      || coord.row >= MAX_XLSX_ROWS
      || coord.col >= MAX_XLSX_COLUMNS
    ) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "A cell note is attached to an invalid coordinate.",
      );
    }
    if (!cell.note.author || cell.note.author.trim().length === 0) {
      throw new XlsxWorkbookFormatError("invalid-file", "A cell note has an empty author.");
    }
    if (typeof cell.note.text !== "string") {
      throw new XlsxWorkbookFormatError("invalid-file", "A cell note has invalid text.");
    }
    return [{ row: coord.row, col: coord.col, ...cell.note } satisfies XlsxCoreNoteRecord];
  }).sort((left, right) => left.row - right.row || left.col - right.col);
  if (result.length > MAX_XLSX_NOTES_PER_SHEET) {
    throw new XlsxWorkbookFormatError(
      "file-too-large",
      "A worksheet contains too many cell notes.",
    );
  }
  return result;
}


export class CoreCommentPersonRegistry {
  private readonly byId = new Map<string, XlsxCoreCommentPersonRecord>();

  add(person: XlsxCoreCommentPersonRecord): void {
    const existing = this.byId.get(person.id);
    if (existing) {
      if (
        existing.displayName !== person.displayName
        || existing.userId !== person.userId
        || existing.providerId !== person.providerId
      ) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          "A threaded-comment participant ID has conflicting identity metadata.",
        );
      }
      return;
    }
    this.byId.set(person.id, { ...person });
  }

  values(): XlsxCoreCommentPersonRecord[] {
    return [...this.byId.values()];
  }
}


export function stateThreadedCommentsToCore(
  sheet: Worksheet,
  persons: CoreCommentPersonRegistry,
): XlsxCoreThreadedCommentRecord[] {
  const result: XlsxCoreThreadedCommentRecord[] = [];
  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (!cell.commentThread) continue;
    const coord = parseKey(key);
    if (
      !Number.isInteger(coord.row)
      || !Number.isInteger(coord.col)
      || coord.row < 0
      || coord.col < 0
      || coord.row >= MAX_XLSX_ROWS
      || coord.col >= MAX_XLSX_COLUMNS
    ) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "A threaded comment is attached to an invalid coordinate.",
      );
    }
    const thread = normalizeCellCommentThread(cell.commentThread);
    if (!thread) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "A cell contains an invalid threaded-comment thread.",
      );
    }
    for (const person of thread.persons) persons.add(person);
    for (const comment of thread.comments) {
      result.push({
        row: coord.row,
        col: coord.col,
        id: comment.id,
        ...(comment.parentId ? { parentId: comment.parentId } : {}),
        personId: comment.personId,
        createdAt: comment.createdAt,
        text: comment.text,
        ...(comment.done !== undefined ? { done: comment.done } : {}),
        ...(comment.mentions ? {
          mentions: comment.mentions.map((mention) => ({ ...mention })),
        } : {}),
      });
    }
  }
  return result.sort((left, right) => left.row - right.row || left.col - right.col);
}
