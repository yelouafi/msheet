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
  labelToCoord,
  parseKey,
} from "@msheet/core/cell-address";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import {
  getNamedRangeScope,
  getNamedRangeStorageKey,
  isValidNamedRangeName,
  resolveNamedRange,
} from "@msheet/core/named-ranges";
import { numberBackend, numericToApproxNumber } from "@msheet/core/numeric";
import { DEFAULT_COLS, DEFAULT_ROWS } from "@msheet/core/spreadsheet-defaults";
import {
  normalizeDocumentColor,
  normalizeDocumentCustomColors,
} from "@msheet/core/document-colors";
import { normalizeChartSpec } from "@msheet/core/charts";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  normalizeConditionalFormatRules,
} from "@msheet/conditional-formatting";
import {
  isValidSpreadsheetTableName,
  normalizeSpreadsheetTableStyleOptions,
} from "@msheet/core/tables";
import type {
  BorderLineStyle,
  BorderStyle,
  CellData,
  CellFormat,
  CellHyperlink,
  CellNote,
  CellValue,
  ChartCellReference,
  ChartAxisSpec,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSeriesStyle,
  ChartSheetObject,
  ChartTextSpec,
  ImageSheetObject,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  DataValidationComparisonOperator,
  DataValidationListSource,
  DataValidationNumericMode,
  DataValidationOperand,
  DataValidationRule,
  NamedRange,
  SpreadsheetTable,
  SpreadsheetTableColumn,
  Worksheet,
  WorksheetFilter,
  WorksheetFilterCriterion,
  WorksheetFilterLeafCriterion,
  WorksheetFilterSort,
  WorksheetFilterValue,
  WorksheetOutlineGroup,
} from "@msheet/core/types";
import { inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import { translateFormulaReferences } from "@msheet/formula-language";
import {
  computePivotResult,
  computePivotTabularLayout,
  createPersistedPivotDefinition,
  createPivotGeneratedRegion,
  getPivotDateGroupingMemberDisplayValue,
  getPivotManualGroupingMemberId,
  isSupportedPivotDateGroupingLevels,
  materializePivotDateGroupings,
  materializePivotManualGroupings,
  materializePivotNumericGroupings,
  normalizeCellCommentThread,
  normalizeDataValidationRules,
  normalizeWorksheetPrintSettings,
  normalizeWorksheetProtection,
  resolvePivotChartData,
  resolvePivotSource,
  resolveRangeChartData,
  restorePersistedSpreadsheetPivotTable,
  type NormalizedPivotDefinition,
  type PersistedSpreadsheetPivotTableV6,
  type PivotDateGroupingLevel,
  type PivotFilter,
  type PivotManualGroupingRule,
  type PivotMeasure,
  type PivotNumericGroupingRule,
  type PivotResult,
  type PivotSource,
  type PivotTabularLayout,
  type ResolvedPivotSource,
  type WorkbookDocument,
} from "@msheet/workbook";
import {
  normalizeSpreadsheetFormula,
  readXlsx,
  serializeSpreadsheetFormula,
  writeXlsx,
} from "@msheet/xlsx";
import type {
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreChartCellReferenceRecord,
  XlsxCoreChartAxisRecord,
  XlsxCoreChartRangeReferenceRecord,
  XlsxCoreChartRecord,
  XlsxCoreChartSeriesRecord,
  XlsxCoreChartSeriesStyleRecord,
  XlsxCoreChartTextRecord,
  XlsxCoreCommentPersonRecord,
  XlsxCoreBorderRecord,
  XlsxCoreBorderSideRecord,
  XlsxCoreConditionalFormatCondition,
  XlsxCoreConditionalFormatFormulaOperand,
  XlsxCoreConditionalFormatOperand,
  XlsxCoreConditionalFormatRuleRecord,
  XlsxCoreConditionalFormatStop,
  XlsxCoreAutoFilterRecord,
  XlsxCoreCustomFilterRecord,
  XlsxCoreFilterCriterionRecord,
  XlsxCoreDateSystem,
  XlsxCoreDataValidationRecord,
  XlsxCoreDataValidationType,
  XlsxCoreDefinedNameRecord,
  XlsxCoreHyperlinkRecord,
  XlsxCoreImageRecord,
  XlsxCoreNoteRecord,
  XlsxCorePivotCacheRecord,
  XlsxCorePivotTableRecord,
  XlsxCorePrintSettingsRecord,
  XlsxCoreProtectionRecord,
  XlsxCoreStyleRecord,
  XlsxCoreTableRecord,
  XlsxCoreThreadedCommentRecord,
  XlsxCoreWorkbookRecord,
  XlsxCoreWorksheetRecord,
} from "@msheet/xlsx";
import { decodeBase64, encodeBase64 } from "./binary-base64";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarning,
  type XlsxCompatibilityWarningCode,
} from "@msheet/xlsx";

export interface ParsedXlsxWorkbook {
  document: WorkbookDocument;
  /** @deprecated Use document. */
  state: WorkbookDocument;
  warnings: XlsxCompatibilityWarning[];
}

export interface SerializedXlsxWorkbook {
  bytes: Uint8Array;
  warnings: XlsxCompatibilityWarning[];
}

const EXCEL_COLUMN_CHARACTER_PIXELS = 7;
const EXCEL_COLUMN_PADDING_PIXELS = 5;
const POINTS_TO_PIXELS = 96 / 72;
const DATE_1904_SERIAL_OFFSET = 1_462;
const EXCEL_EPOCH_MILLISECONDS = Date.UTC(1899, 11, 30);
const DAY_MILLISECONDS = 24 * 60 * 60 * 1_000;
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_XLSX_NAMED_RANGE_CELLS = 100_000;
const MAX_XLSX_HYPERLINK_CELLS = 100_000;
const MAX_XLSX_NOTES_PER_SHEET = 100_000;
const MAX_XLSX_DATA_VALIDATION_LITERAL_LIST_LENGTH = 255;
const MAX_XLSX_DATA_VALIDATION_TITLE_LENGTH = 32;
const MAX_XLSX_DATA_VALIDATION_PROMPT_LENGTH = 255;
const MAX_XLSX_DATA_VALIDATION_ERROR_LENGTH = 225;

class WarningBag {
  private readonly warnings = new Map<string, XlsxCompatibilityWarning>();

  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void {
    const key = JSON.stringify([code, sheetName ?? null, message]);
    if (!this.warnings.has(key)) {
      this.warnings.set(key, {
        code,
        message,
        ...(sheetName ? { sheetName } : {}),
      });
    }
  }

  addAll(warnings: readonly XlsxCompatibilityWarning[]): void {
    for (const warning of warnings) {
      this.add(warning.code, warning.message, warning.sheetName);
    }
  }

  values(): XlsxCompatibilityWarning[] {
    return [...this.warnings.values()];
  }
}

function xlsxPrintSettingsToWorkbook(
  source: XlsxCorePrintSettingsRecord | undefined,
) {
  return normalizeWorksheetPrintSettings(source
    ? {
        ...source,
        printArea: source.printArea?.map((range) => ({
          start: { ...range.start },
          end: { ...range.end },
        })),
        manualRowBreaks: source.manualRowBreaks ? [...source.manualRowBreaks] : undefined,
        manualColumnBreaks: source.manualColumnBreaks
          ? [...source.manualColumnBreaks]
          : undefined,
        headerFooter: source.headerFooter
          ? {
              header: source.headerFooter.header
                ? { ...source.headerFooter.header }
                : undefined,
              footer: source.headerFooter.footer
                ? { ...source.headerFooter.footer }
                : undefined,
            }
          : undefined,
      }
    : undefined);
}

function xlsxProtectionToWorkbook(
  source: XlsxCoreProtectionRecord | undefined,
) {
  return normalizeWorksheetProtection(source
    ? {
        permissions: { ...source.permissions },
        verifier: source.verifier ? { ...source.verifier } : undefined,
        editableRanges: source.editableRanges?.map((range) => ({
          name: range.name,
          ranges: range.ranges.map((area) => ({
            start: { ...area.start },
            end: { ...area.end },
          })),
          access: range.access.kind === "password"
            ? { kind: "password", verifier: { ...range.access.verifier } }
            : { kind: "open" },
        })),
      }
    : undefined);
}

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

function isPercentFormat(format: string | undefined): boolean {
  return !!format && /(^|[^\\])%/.test(format);
}

function normalizeExcelSerial(value: number, dateSystem: XlsxCoreDateSystem): number {
  return dateSystem === "1904" ? value + DATE_1904_SERIAL_OFFSET : value;
}

function serialToIso(value: number): string {
  return new Date(EXCEL_EPOCH_MILLISECONDS + value * DAY_MILLISECONDS).toISOString();
}

function isIsoRepresentableSerial(value: number): boolean {
  const time = new Date(EXCEL_EPOCH_MILLISECONDS + value * DAY_MILLISECONDS).getTime();
  return !Number.isNaN(time);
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

function coreStyleToCellFormat(style: XlsxCoreStyleRecord): CellFormat | undefined {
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
  if (style.alignment?.horizontal) format.align = style.alignment.horizontal;
  if (style.alignment?.vertical) format.verticalAlign = style.alignment.vertical;
  if (style.alignment?.wrapText) format.wrapStyle = "wrap";
  if (style.alignment?.indent !== undefined) format.indent = style.alignment.indent;
  if (style.numberFormat && style.numberFormat !== "General") {
    format.displayFormat = style.numberFormat;
  }
  if (style.protection) {
    format.locked = style.protection.locked;
    format.hiddenFormula = style.protection.hiddenFormula;
  }
  return Object.keys(format).length > 0 ? format : undefined;
}

function coreDifferentialStyleToCellFormat(
  style: XlsxCoreStyleRecord | undefined,
  warnings: WarningBag,
  sheetName: string,
): CellFormat {
  if (!style) return {};
  const format: CellFormat = {};
  const font = style.font;
  if (font?.bold !== undefined) format.bold = font.bold;
  if (font?.italic !== undefined) format.italic = font.italic;
  if (font?.underline !== undefined) format.underline = font.underline;
  if (font?.strikethrough !== undefined) format.strikethrough = font.strikethrough;
  if (font?.family) format.fontFamily = font.family;
  if (font?.size !== undefined) format.fontSize = font.size;
  if (font?.color) format.textColor = font.color;
  if (style.fillColor) format.bgColor = style.fillColor;
  if (style.alignment?.horizontal) format.align = style.alignment.horizontal;
  if (style.alignment?.vertical) format.verticalAlign = style.alignment.vertical;
  if (style.alignment?.wrapText !== undefined) {
    format.wrapStyle = style.alignment.wrapText ? "wrap" : "overflow";
  }
  if (style.alignment?.indent !== undefined) format.indent = style.alignment.indent;
  if (style.numberFormat && style.numberFormat !== "General") {
    format.displayFormat = style.numberFormat;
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
  }
}

function coreConditionalFormatsToState(
  rules: readonly XlsxCoreConditionalFormatRuleRecord[],
  differentialStyles: readonly XlsxCoreStyleRecord[],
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

function unquoteExcelSheetName(value: string): string {
  const trimmed = value.trim();
  return trimmed.startsWith("'") && trimmed.endsWith("'")
    ? trimmed.slice(1, -1).replace(/''/g, "'")
    : trimmed;
}

function findStateSheetIdByName(
  sheets: Readonly<Record<string, Worksheet>>,
  name: string,
): string | undefined {
  const normalized = name.normalize("NFC").toLocaleLowerCase();
  return Object.values(sheets).find((sheet) => (
    sheet.name.normalize("NFC").toLocaleLowerCase() === normalized
  ))?.id;
}

function parseDataValidationRangeSource(
  expression: string,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
): Extract<DataValidationListSource, { kind: "range" }> | null {
  const normalized = expression.trim().replace(/^=/, "");
  const separator = normalized.lastIndexOf("!");
  const sheetId = separator < 0
    ? currentSheetId
    : findStateSheetIdByName(
        sheets,
        unquoteExcelSheetName(normalized.slice(0, separator)),
      );
  if (!sheetId) return null;
  const rangeText = separator < 0 ? normalized : normalized.slice(separator + 1);
  const [startText, endText = startText, extra] = rangeText.split(":");
  if (
    extra !== undefined
    || !startText
    || !endText
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(startText)
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(endText)
  ) return null;
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) return null;
  return {
    kind: "range",
    sheetId,
    range: { start, end },
  };
}

function parseDataValidationCellReference(
  expression: string,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
): { sheetId: string; row: number; col: number } | null {
  const source = parseDataValidationRangeSource(expression, currentSheetId, sheets);
  if (
    !source
    || source.range.start.row !== source.range.end.row
    || source.range.start.col !== source.range.end.col
  ) return null;
  return {
    sheetId: source.sheetId,
    row: source.range.start.row,
    col: source.range.start.col,
  };
}

function resolveStaticIndirectValidationSource(
  expression: string,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
): Extract<DataValidationListSource, { kind: "namedRange" }> | null {
  const indirect = expression.trim().replace(/^=/, "").match(/^INDIRECT\((.*)\)$/i);
  if (!indirect?.[1]) return null;
  const argument = indirect[1].trim();
  const offset = argument.match(/^OFFSET\((.*),\s*([+-]?\d+)\s*,\s*([+-]?\d+)\s*\)$/i);
  const reference = parseDataValidationCellReference(
    offset?.[1]?.trim() ?? argument,
    currentSheetId,
    sheets,
  );
  if (!reference) return null;
  const rowOffset = offset?.[2] ? Number(offset[2]) : 0;
  const colOffset = offset?.[3] ? Number(offset[3]) : 0;
  const row = reference.row + rowOffset;
  const col = reference.col + colOffset;
  if (
    !Number.isSafeInteger(row)
    || !Number.isSafeInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) return null;
  const cell = sheets[reference.sheetId]?.cells[cellKey(row, col)];
  const value = typeof cell?.value === "string"
    ? cell.value
    : cell?.input && !cell.input.trimStart().startsWith("=")
      ? cell.input
      : undefined;
  const name = value?.trim();
  if (!name || !isValidNamedRangeName(name)) return null;
  const namedRange = resolveNamedRange(namedRanges, name, currentSheetId);
  return namedRange ? { kind: "namedRange", name: namedRange.name } : null;
}

function parseLiteralValidationList(expression: string): string[] | null {
  const trimmed = expression.trim();
  if (trimmed.length < 2 || !trimmed.startsWith('"') || !trimmed.endsWith('"')) {
    return null;
  }
  return trimmed
    .slice(1, -1)
    .split(",")
    .map((value) => value.replace(/""/g, '"'));
}

function coreDataValidationListSourceToState(
  formula: string,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): DataValidationListSource | null {
  const literal = parseLiteralValidationList(formula);
  if (literal) return { kind: "literal", values: literal };
  const range = parseDataValidationRangeSource(formula, currentSheetId, sheets);
  if (range) return range;
  const indirect = resolveStaticIndirectValidationSource(
    formula,
    currentSheetId,
    sheets,
    namedRanges,
  );
  if (indirect) {
    warnings.add(
      "data-validation",
      "A dynamic INDIRECT validation source was flattened to its currently resolved named range.",
      sheetName,
    );
    return indirect;
  }
  const namedRange = formula.trim().replace(/^=/, "");
  if (isValidNamedRangeName(namedRange)) {
    return { kind: "namedRange", name: namedRange };
  }
  warnings.add(
    "data-validation",
    "An unsupported formula-based validation list source was not imported.",
    sheetName,
  );
  return null;
}

function coreDataValidationOperandToState(
  formula: string,
): DataValidationOperand {
  const trimmed = formula.trim();
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed)) {
    const value = Number(trimmed);
    if (Number.isFinite(value)) return { kind: "literal", value };
  }
  return {
    kind: "formula",
    formula: trimmed.startsWith("=") ? trimmed : `=${trimmed}`,
  };
}

const CORE_DATA_VALIDATION_MODES: Readonly<Record<
  Exclude<XlsxCoreDataValidationType, "list" | "custom">,
  DataValidationNumericMode
>> = {
  whole: "wholeNumber",
  decimal: "decimal",
  date: "date",
  time: "time",
  textLength: "textLength",
};

function visibleDataValidationMessage(
  visible: boolean,
  title: string | undefined,
  message: string | undefined,
  warnings: WarningBag,
  sheetName: string,
): { title?: string; message?: string } | undefined {
  if (!visible) {
    if (title !== undefined || message !== undefined) {
      warnings.add(
        "data-validation",
        "A hidden data-validation prompt or error message was not imported.",
        sheetName,
      );
    }
    return undefined;
  }
  return title !== undefined || message !== undefined
    ? {
        ...(title !== undefined ? { title } : {}),
        ...(message !== undefined ? { message } : {}),
      }
    : undefined;
}

function coreDataValidationsToState(
  records: readonly XlsxCoreDataValidationRecord[],
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): DataValidationRule[] | undefined {
  const mapped: DataValidationRule[] = [];
  for (const record of records) {
    const ranges = record.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    }));
    const first = ranges[0]?.start;
    if (!first) continue;
    let condition: DataValidationRule["condition"] | null = null;
    let presentation: DataValidationRule["presentation"] | undefined;
    if (record.type === "list") {
      const source = record.formula1
        ? coreDataValidationListSourceToState(
            record.formula1,
            currentSheetId,
            sheets,
            namedRanges,
            warnings,
            sheetName,
          )
        : null;
      if (!source) continue;
      const booleanMarker = record.showDropDown
        && source.kind === "literal"
        && source.values.length === 2
        && source.values[0]?.trim().toLocaleUpperCase() === "TRUE"
        && source.values[1]?.trim().toLocaleUpperCase() === "FALSE";
      if (booleanMarker) {
        condition = { kind: "boolean" };
        presentation = { kind: "checkbox" };
      } else {
        condition = {
          kind: "list",
          source,
          ...(source.kind === "literal" ? { values: [...source.values] } : {}),
        };
        if (record.showDropDown) {
          warnings.add(
            "data-validation",
            "A suppressed Excel validation-list dropdown is imported with the normal msheet presentation.",
            sheetName,
          );
        }
      }
    } else if (record.type === "custom") {
      if (!record.formula1) continue;
      condition = {
        kind: "customFormula",
        formula: record.formula1.startsWith("=")
          ? record.formula1
          : `=${record.formula1}`,
        formulaAnchor: { ...first },
      };
    } else {
      if (!record.formula1 || !record.operator) continue;
      const operand = coreDataValidationOperandToState(record.formula1);
      const between = record.operator === "between" || record.operator === "notBetween";
      condition = {
        kind: "number",
        mode: CORE_DATA_VALIDATION_MODES[record.type],
        operator: record.operator,
        operand,
        ...(between && record.formula2
          ? { operand2: coreDataValidationOperandToState(record.formula2) }
          : {}),
        ...(operand.kind === "formula"
          || (between && record.formula2
            && coreDataValidationOperandToState(record.formula2).kind === "formula")
          ? { formulaAnchor: { ...first } }
          : {}),
      };
    }
    if (!condition) continue;
    const inputMessage = visibleDataValidationMessage(
      record.showInputMessage,
      record.promptTitle,
      record.prompt,
      warnings,
      sheetName,
    );
    const errorMessage = visibleDataValidationMessage(
      record.showErrorMessage,
      record.errorTitle,
      record.error,
      warnings,
      sheetName,
    );
    mapped.push({
      id: `xlsx-dv-${mapped.length + 1}`,
      ranges,
      condition,
      ...(presentation ? { presentation } : {}),
      invalidBehavior: !record.showErrorMessage
        ? "allow"
        : record.errorStyle === "stop" ? "reject" : "warn",
      allowBlank: record.allowBlank,
      ...(inputMessage ? { inputMessage } : {}),
      ...(errorMessage ? { errorMessage } : {}),
    });
  }
  const normalized = normalizeDataValidationRules(mapped);
  if ((normalized?.length ?? 0) < mapped.length) {
    warnings.add(
      "data-validation",
      "An invalid data-validation rule was not imported.",
      sheetName,
    );
  }
  return normalized;
}

function coreHyperlinkToState(
  record: XlsxCoreHyperlinkRecord,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): CellHyperlink | null {
  const metadata = {
    ...(record.tooltip !== undefined ? { tooltip: record.tooltip } : {}),
    ...(record.display !== undefined ? { display: record.display } : {}),
  };
  if (record.externalTarget) {
    return {
      kind: "external",
      target: record.externalTarget,
      ...(record.location !== undefined ? { location: record.location } : {}),
      ...metadata,
    };
  }
  const location = record.location?.trim().replace(/^#/, "");
  if (!location) return null;
  const range = parseDataValidationRangeSource(location, currentSheetId, sheets);
  if (range) return { ...range, ...metadata };
  if (isValidNamedRangeName(location)) {
    const resolved = resolveNamedRange(namedRanges, location, currentSheetId);
    return {
      kind: "namedRange",
      name: resolved?.name ?? location,
      ...metadata,
    };
  }
  warnings.add(
    "hyperlinks",
    "A worksheet hyperlink with an unsupported internal location was not imported.",
    sheetName,
  );
  return null;
}

function applyCoreHyperlinksToState(
  records: readonly XlsxCoreHyperlinkRecord[],
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
  namedRanges: Record<string, NamedRange>,
  warnings: WarningBag,
  sheetName: string,
): void {
  const sheet = sheets[currentSheetId];
  if (!sheet) return;
  let expandedCellCount = 0;
  for (const record of records) {
    const hyperlink = coreHyperlinkToState(
      record,
      currentSheetId,
      sheets,
      namedRanges,
      warnings,
      sheetName,
    );
    if (!hyperlink) continue;
    const cellCount = (record.range.end.row - record.range.start.row + 1)
      * (record.range.end.col - record.range.start.col + 1);
    expandedCellCount += cellCount;
    if (expandedCellCount > MAX_XLSX_HYPERLINK_CELLS) {
      throw new XlsxWorkbookFormatError(
        "file-too-large",
        "Worksheet hyperlinks exceed the supported cell expansion limit.",
      );
    }
    for (let row = record.range.start.row; row <= record.range.end.row; row += 1) {
      for (let col = record.range.start.col; col <= record.range.end.col; col += 1) {
        const key = cellKey(row, col);
        const existing = sheet.cells[key];
        sheet.cells[key] = {
          ...(existing ?? { input: "", value: null }),
          hyperlink: hyperlink.kind === "range"
            ? {
                ...hyperlink,
                range: {
                  start: { ...hyperlink.range.start },
                  end: { ...hyperlink.range.end },
                },
              }
            : { ...hyperlink },
        };
      }
    }
  }
}

function applyCoreNotesToState(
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

function applyCoreThreadedCommentsToState(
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

function coreValueToCellValue(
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
      const timestamp = Date.parse(value.value);
      return {
        kind: "number",
        value: (timestamp - EXCEL_EPOCH_MILLISECONDS) / DAY_MILLISECONDS,
      };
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

function coreCellToCellData(
  cell: XlsxCoreCellRecord,
  warnings: WarningBag,
  sheetName: string,
  style: XlsxCoreStyleRecord,
  dateSystem: XlsxCoreDateSystem,
): CellData | null {
  const rawNumber = cell.value?.kind === "number" ? cell.value.value : undefined;
  const inferredTemporalKind = rawNumber === undefined
    ? undefined
    : inferTemporalInputKindFromDisplayFormat(style.numberFormat, rawNumber);
  const temporalKind = inferredTemporalKind !== undefined
    && rawNumber !== undefined
    && isIsoRepresentableSerial(normalizeExcelSerial(rawNumber, dateSystem))
    ? inferredTemporalKind
    : undefined;
  const value = coreValueToCellValue(
    cell.value,
    warnings,
    sheetName,
    dateSystem,
    temporalKind !== undefined,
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
      const percent = isPercentFormat(format?.displayFormat);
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

function importCellBorders(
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

function inferWorksheetFilterValue(
  raw: string,
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): WorksheetFilterValue {
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    if (!cell) continue;
    if (typeof cell.value === "string" && cell.value === raw) return cell.value;
    if (typeof cell.value === "number" && (cell.input === raw || String(cell.value) === raw)) {
      return cell.value;
    }
    if (typeof cell.value === "boolean" && (
      cell.input.toUpperCase() === raw.toUpperCase()
      || String(cell.value).toUpperCase() === raw.toUpperCase()
    )) return cell.value;
  }
  if (/^(?:true|false)$/i.test(raw)) return raw.toLowerCase() === "true";
  const numeric = Number(raw);
  return raw.trim() !== "" && Number.isFinite(numeric) ? numeric : raw;
}

function worksheetFilterColumnIsDate(
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): boolean {
  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    const cell = sheet.cells[cellKey(row, col)];
    const displayFormat = cell?.format?.displayFormat;
    const numericValue = typeof cell?.value === "number" ? cell.value : Number(cell?.input ?? 0);
    if (
      displayFormat
      && inferTemporalInputKindFromDisplayFormat(
        displayFormat,
        Number.isFinite(numericValue) ? numericValue : 0,
      ) === "date"
    ) {
      return true;
    }
  }
  return false;
}

function parseExcelWildcardPattern(raw: string): {
  value: string;
  leading: boolean;
  trailing: boolean;
} | null {
  let value = "";
  let escaped = false;
  const stars: number[] = [];
  for (let index = 0; index < raw.length; index += 1) {
    const character = raw[index]!;
    if (escaped) {
      value += character;
      escaped = false;
      continue;
    }
    if (character === "~") {
      escaped = true;
      continue;
    }
    if (character === "?") return null;
    if (character === "*") {
      stars.push(value.length);
      continue;
    }
    value += character;
  }
  if (escaped) value += "~";
  const leading = stars[0] === 0;
  const trailing = stars[stars.length - 1] === value.length;
  if (stars.some((position) => position !== 0 && position !== value.length)) return null;
  return { value, leading, trailing };
}

function coreCustomFilterToState(
  filter: XlsxCoreCustomFilterRecord,
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
): WorksheetFilterLeafCriterion | null {
  const { operator, value: raw } = filter;
  if (operator === "equal" || operator === "notEqual") {
    if (raw === "") return { type: operator === "equal" ? "blank" : "nonBlank" };
    const wildcard = parseExcelWildcardPattern(raw);
    if (!wildcard) return null;
    const type = wildcard.leading && wildcard.trailing
      ? operator === "equal" ? "contains" : "notContains"
      : wildcard.leading
        ? operator === "equal" ? "endsWith" : "notEndsWith"
        : wildcard.trailing
          ? operator === "equal" ? "beginsWith" : "notBeginsWith"
          : operator === "equal" ? "equals" : "notEquals";
    const inferredValue = wildcard.leading || wildcard.trailing
      ? wildcard.value
      : inferWorksheetFilterValue(wildcard.value, sheet, range, col);
    if (
      !wildcard.leading
      && !wildcard.trailing
      && typeof inferredValue === "number"
      && worksheetFilterColumnIsDate(sheet, range, col)
    ) {
      return {
        type: operator === "equal" ? "dateEquals" : "dateNotEquals",
        value: inferredValue,
      };
    }
    return {
      type,
      value: inferredValue,
    };
  }
  const value = Number(raw);
  if (!Number.isFinite(value)) return null;
  const date = worksheetFilterColumnIsDate(sheet, range, col);
  const type = date
    ? ({
        greaterThan: "dateAfter",
        greaterThanOrEqual: "dateOnOrAfter",
        lessThan: "dateBefore",
        lessThanOrEqual: "dateOnOrBefore",
      } as const)[operator]
    : ({
        greaterThan: "greaterThan",
        greaterThanOrEqual: "greaterThanOrEqual",
        lessThan: "lessThan",
        lessThanOrEqual: "lessThanOrEqual",
      } as const)[operator];
  return type ? { type, value } : null;
}

function coreFilterCriterionToState(
  criterion: XlsxCoreFilterCriterionRecord,
  sheet: Worksheet,
  range: XlsxCoreAutoFilterRecord["range"],
  col: number,
  differentialStyles: readonly XlsxCoreStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
): WorksheetFilterCriterion | null {
  if (criterion.kind === "values") {
    return {
      type: "oneOf",
      values: criterion.values.map((value) => inferWorksheetFilterValue(value, sheet, range, col)),
      ...(criterion.includeBlank ? { includeBlank: true } : {}),
    };
  }
  if (criterion.kind === "color") {
    const style = differentialStyles[criterion.differentialStyleIndex];
    if (!style) {
      warnings.add("tables-and-filters", "A color filter referencing a missing style was not imported.", sheetName);
      return null;
    }
    const color = criterion.target === "fill" ? style.fillColor : style.font?.color;
    return {
      type: "color",
      target: criterion.target === "fill" ? "bgColor" : "textColor",
      ...(color ? { color } : {}),
    };
  }
  const leaves = criterion.criteria.map((entry) => (
    coreCustomFilterToState(entry, sheet, range, col)
  ));
  if (leaves.some((leaf) => !leaf)) {
    warnings.add("tables-and-filters", "An unsupported wildcard filter was not imported.", sheetName);
    return null;
  }
  if (leaves.length === 1) return leaves[0]!;
  if (leaves.length === 2) {
    return {
      type: "compound",
      operator: criterion.join,
      criteria: [leaves[0]!, leaves[1]!],
    };
  }
  return null;
}

function coreAutoFilterToState(
  source: XlsxCoreAutoFilterRecord,
  sheet: Worksheet,
  differentialStyles: readonly XlsxCoreStyleRecord[],
  warnings: WarningBag,
  sheetName: string,
): WorksheetFilter {
  const criteria: Record<number, WorksheetFilterCriterion> = {};
  for (const column of source.columns) {
    const mapped = coreFilterCriterionToState(
      column.criterion,
      sheet,
      source.range,
      column.col,
      differentialStyles,
      warnings,
      sheetName,
    );
    if (mapped) criteria[column.col] = mapped;
  }
  let sort: WorksheetFilterSort | undefined;
  if (source.sort?.kind === "value") {
    sort = { kind: "value", col: source.sort.col, order: source.sort.order };
  } else if (source.sort) {
    const style = differentialStyles[source.sort.differentialStyleIndex];
    if (!style) {
      warnings.add("tables-and-filters", "A color sort referencing a missing style was not imported.", sheetName);
    } else {
      const color = source.sort.target === "fill" ? style.fillColor : style.font?.color;
      sort = {
        kind: "color",
        col: source.sort.col,
        target: source.sort.target === "fill" ? "bgColor" : "textColor",
        ...(color ? { color } : {}),
      };
    }
  }
  return {
    range: source.range,
    criteria,
    ...(sort ? { sort } : {}),
  };
}

function coreWorksheetToWorksheet(
  source: XlsxCoreWorksheetRecord,
  sheetId: string,
  warnings: WarningBag,
  styles: readonly XlsxCoreStyleRecord[],
  differentialStyles: readonly XlsxCoreStyleRecord[],
  dateSystem: XlsxCoreDateSystem,
): Worksheet {
  const tabColor = normalizeDocumentColor(source.tabColor);
  const cells: Record<string, CellData> = {};
  let maxRow = 0;
  let maxCol = 0;
  const borderRecords: Array<readonly [XlsxCoreCellRecord, XlsxCoreBorderRecord | undefined]> = [];
  for (const cell of source.cells) {
    const style = styles[cell.styleIndex ?? 0] ?? {};
    const data = coreCellToCellData(cell, warnings, source.name, style, dateSystem);
    if (data) cells[cellKey(cell.row, cell.col)] = data;
    borderRecords.push([cell, style.border]);
    maxRow = Math.max(maxRow, cell.row + 1);
    maxCol = Math.max(maxCol, cell.col + 1);
  }
  const merges = Object.fromEntries(source.merges.map((merge) => {
    maxRow = Math.max(maxRow, merge.end.row + 1);
    maxCol = Math.max(maxCol, merge.end.col + 1);
    return [cellKey(merge.start.row, merge.start.col), merge];
  }));
  if (source.autoFilter) {
    maxRow = Math.max(maxRow, source.autoFilter.range.end.row + 1);
    maxCol = Math.max(maxCol, source.autoFilter.range.end.col + 1);
  }
  for (const table of source.tables ?? []) {
    maxRow = Math.max(maxRow, table.range.end.row + 1);
    maxCol = Math.max(maxCol, table.range.end.col + 1);
  }
  for (const rule of source.conditionalFormats ?? []) {
    for (const range of rule.ranges) {
      maxRow = Math.max(maxRow, range.end.row + 1);
      maxCol = Math.max(maxCol, range.end.col + 1);
    }
  }
  for (const rule of source.dataValidations ?? []) {
    for (const range of rule.ranges) {
      maxRow = Math.max(maxRow, range.end.row + 1);
      maxCol = Math.max(maxCol, range.end.col + 1);
    }
  }
  for (const hyperlink of source.hyperlinks ?? []) {
    maxRow = Math.max(maxRow, hyperlink.range.end.row + 1);
    maxCol = Math.max(maxCol, hyperlink.range.end.col + 1);
  }
  for (const note of source.notes ?? []) {
    maxRow = Math.max(maxRow, note.row + 1);
    maxCol = Math.max(maxCol, note.col + 1);
  }
  for (const comment of source.threadedComments ?? []) {
    maxRow = Math.max(maxRow, comment.row + 1);
    maxCol = Math.max(maxCol, comment.col + 1);
  }
  for (const range of source.printSettings?.printArea ?? []) {
    maxRow = Math.max(maxRow, range.end.row + 1);
    maxCol = Math.max(maxCol, range.end.col + 1);
  }
  for (const row of source.printSettings?.manualRowBreaks ?? []) {
    maxRow = Math.max(maxRow, row + 1);
  }
  for (const col of source.printSettings?.manualColumnBreaks ?? []) {
    maxCol = Math.max(maxCol, col + 1);
  }
  if (source.printSettings?.repeatRows) {
    maxRow = Math.max(maxRow, source.printSettings.repeatRows.end + 1);
  }
  if (source.printSettings?.repeatColumns) {
    maxCol = Math.max(maxCol, source.printSettings.repeatColumns.end + 1);
  }
  for (const editableRange of source.protection?.editableRanges ?? []) {
    for (const range of editableRange.ranges) {
      maxRow = Math.max(maxRow, range.end.row + 1);
      maxCol = Math.max(maxCol, range.end.col + 1);
    }
  }
  if (source.visibility === "very-hidden") {
    warnings.add(
      "sheet-visibility",
      "Very-hidden worksheets are imported as ordinarily hidden worksheets.",
      source.name,
    );
  }
  const rowGroups = coreDimensionsToOutlineGroups(
    source.rows.map((dimension) => ({
      start: dimension.index,
      end: dimension.index,
      hidden: dimension.hidden,
      outlineLevel: dimension.outlineLevel,
      collapsed: dimension.collapsed,
    })),
    "row",
  );
  const columnGroups = coreDimensionsToOutlineGroups(
    source.columns.map((dimension) => ({
      start: dimension.min,
      end: dimension.max,
      hidden: dimension.hidden,
      outlineLevel: dimension.outlineLevel,
      collapsed: dimension.collapsed,
    })),
    "column",
  );
  const worksheet: Worksheet = {
    id: sheetId,
    name: source.name,
    visibility: source.visibility === "visible" ? "visible" : "hidden",
    ...(tabColor ? { tabColor } : {}),
    showGridlines: source.showGridlines,
    gridRows: Math.max(DEFAULT_ROWS, maxRow),
    gridCols: Math.max(DEFAULT_COLS, maxCol),
    cells,
    borderEdges: {},
    merges,
    columnWidths: {},
    rowHeights: {},
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    frozenRows: source.frozenRows,
    frozenColumns: source.frozenColumns,
    printSettings: xlsxPrintSettingsToWorkbook(source.printSettings),
    protection: xlsxProtectionToWorkbook(source.protection),
    ...(rowGroups.length > 0 ? { rowGroups } : {}),
    ...(columnGroups.length > 0 ? { columnGroups } : {}),
    ...(source.conditionalFormats?.length
      ? {
          conditionalFormats: coreConditionalFormatsToState(
            source.conditionalFormats,
            differentialStyles,
            warnings,
            source.name,
          ),
        }
      : {}),
  };
  for (const cell of source.cells) {
    const formula = cell.formula;
    if (formula?.kind !== "array" && formula?.kind !== "dynamic-array") continue;
    if (!formula.reference) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} is missing its projected range.`,
      );
    }
    const range = parseCoreFormulaRange(formula.reference);
    if (range.start.row !== cell.row || range.start.col !== cell.col) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} is not anchored at the start of its range.`,
      );
    }
    const anchorKey = cellKey(cell.row, cell.col);
    const anchor = worksheet.cells[anchorKey];
    if (!anchor) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `An array formula in ${source.name} has no anchor cell.`,
      );
    }
    anchor.spill = {
      kind: "anchor",
      width: range.end.col - range.start.col + 1,
      height: range.end.row - range.start.row + 1,
    };
    for (let row = range.start.row; row <= range.end.row; row++) {
      for (let col = range.start.col; col <= range.end.col; col++) {
        if (row === cell.row && col === cell.col) continue;
        const key = cellKey(row, col);
        const existing = worksheet.cells[key];
        worksheet.cells[key] = {
          input: "",
          value: existing?.value ?? null,
          ...(existing?.format ? { format: existing.format } : {}),
          spill: {
            kind: "child",
            anchor: { row: cell.row, col: cell.col },
          },
        };
      }
    }
    maxRow = Math.max(maxRow, range.end.row + 1);
    maxCol = Math.max(maxCol, range.end.col + 1);
    if (formula.kind === "array") {
      warnings.add(
        "formula-result",
        "Legacy Excel array formulas are imported into the dynamic spill model.",
        source.name,
      );
    }
  }
  for (const dimension of source.columns) {
    for (let col = dimension.min; col <= dimension.max; col++) {
      if (dimension.width !== undefined) {
        worksheet.columnWidths[col] = excelColumnWidthToPixels(dimension.width);
        warnings.add(
          "dimensions-approximated",
          "Excel column widths and row heights are converted approximately.",
          source.name,
        );
      }
      if (
        dimension.hidden
        && !columnGroups.some((group) => (
          group.collapsed && col >= group.start && col <= group.end
        ))
      ) worksheet.hiddenColumns![col] = true;
      maxCol = Math.max(maxCol, col + 1);
    }
  }
  for (const dimension of source.rows) {
    if (dimension.height !== undefined) {
      worksheet.rowHeights[dimension.index] = excelRowHeightToPixels(dimension.height);
      warnings.add(
        "dimensions-approximated",
        "Excel column widths and row heights are converted approximately.",
        source.name,
      );
    }
    if (
      dimension.hidden
      && !rowGroups.some((group) => (
        group.collapsed
        && dimension.index >= group.start
        && dimension.index <= group.end
      ))
    ) worksheet.hiddenRows![dimension.index] = true;
    maxRow = Math.max(maxRow, dimension.index + 1);
  }
  worksheet.gridRows = Math.max(DEFAULT_ROWS, maxRow);
  worksheet.gridCols = Math.max(DEFAULT_COLS, maxCol);
  if (source.autoFilter) {
    worksheet.filters = coreAutoFilterToState(
      source.autoFilter,
      worksheet,
      differentialStyles,
      warnings,
      source.name,
    );
  }
  const activeFilterRanges = [
    ...(source.autoFilter?.columns.length ? [source.autoFilter.range] : []),
    ...(source.tables ?? []).flatMap((table) => (
      table.autoFilter?.columns.length ? [table.autoFilter.range] : []
    )),
  ];
  for (const key of Object.keys(worksheet.hiddenRows ?? {})) {
    const row = Number(key);
    if (activeFilterRanges.some((range) => row > range.start.row && row <= range.end.row)) {
      delete worksheet.hiddenRows![row];
      worksheet.filteredRows![row] = true;
    }
  }
  borderRecords.forEach(([cell, border], index) => importCellBorders(worksheet, cell, border, index));
  return worksheet;
}

interface CoreOutlineDimension {
  readonly start: number;
  readonly end: number;
  readonly hidden?: boolean;
  readonly outlineLevel?: number;
  readonly collapsed?: boolean;
}

function coreDimensionsToOutlineGroups(
  dimensions: readonly CoreOutlineDimension[],
  axis: "row" | "column",
): WorksheetOutlineGroup[] {
  const byIndex = new Map<number, {
    hidden: boolean;
    outlineLevel: number;
    collapsed: boolean;
  }>();
  let maximumLevel = 0;
  for (const dimension of dimensions) {
    for (let index = dimension.start; index <= dimension.end; index += 1) {
      const outlineLevel = dimension.outlineLevel ?? 0;
      maximumLevel = Math.max(maximumLevel, outlineLevel);
      byIndex.set(index, {
        hidden: dimension.hidden === true,
        outlineLevel,
        collapsed: dimension.collapsed === true,
      });
    }
  }
  const indexes = [...byIndex.keys()].sort((left, right) => left - right);
  const groups: WorksheetOutlineGroup[] = [];
  const seenRanges = new Set<string>();
  for (let level = 1; level <= maximumLevel; level += 1) {
    let start: number | null = null;
    let end = -1;
    const finish = () => {
      if (start === null) return;
      const key = `${start}:${end}`;
      if (!seenRanges.has(key)) {
        const collapsed = byIndex.get(end + 1)?.collapsed === true
          || byIndex.get(start - 1)?.collapsed === true
          || byIndex.get(end)?.collapsed === true
          || Array.from({ length: end - start + 1 }, (_, offset) => start! + offset)
            .every((index) => byIndex.get(index)?.hidden === true);
        groups.push({
          id: `xlsx-outline-${axis}-${level}-${start + 1}-${end + 1}`,
          start,
          end,
          collapsed,
        });
        seenRanges.add(key);
      }
      start = null;
      end = -1;
    };
    for (const index of indexes) {
      const included = (byIndex.get(index)?.outlineLevel ?? 0) >= level;
      if (!included || (start !== null && index !== end + 1)) finish();
      if (included) {
        if (start === null) start = index;
        end = index;
      }
    }
    finish();
  }
  return groups.sort((left, right) => (
    left.start - right.start || right.end - left.end || left.id.localeCompare(right.id)
  ));
}

function parseCoreFormulaRange(reference: string): {
  start: { row: number; col: number };
  end: { row: number; col: number };
} {
  const [startText, endText = startText, extra] = reference.split(":");
  const start = startText ? labelToCoord(startText.replace(/\$/g, "")) : null;
  const end = endText ? labelToCoord(endText.replace(/\$/g, "")) : null;
  if (
    extra !== undefined
    || !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `The formula range is invalid: ${JSON.stringify(reference)}.`,
    );
  }
  return { start, end };
}

function parseDefinedNameRange(
  expression: string,
  sheets: Record<string, Worksheet>,
  fallbackSheetId?: string,
): { sheetId: string; start: { row: number; col: number }; end: { row: number; col: number } } | null {
  const separator = expression.lastIndexOf("!");
  let sheetId = fallbackSheetId;
  let rangeText = expression;
  if (separator >= 0) {
    const rawSheetName = expression.slice(0, separator).trim();
    const sheetName = rawSheetName.startsWith("'") && rawSheetName.endsWith("'")
      ? rawSheetName.slice(1, -1).replace(/''/g, "'")
      : rawSheetName;
    const normalizedSheetName = sheetName.normalize("NFC").toLowerCase();
    sheetId = Object.values(sheets).find(
      (sheet) => sheet.name.normalize("NFC").toLowerCase() === normalizedSheetName,
    )?.id;
    rangeText = expression.slice(separator + 1);
  }
  if (!sheetId) return null;
  const [startText, endText = startText, extra] = rangeText.split(":");
  if (extra !== undefined || !startText || !endText) return null;
  if (!/^\$[A-Z]+\$[1-9]\d*$/i.test(startText) || !/^\$[A-Z]+\$[1-9]\d*$/i.test(endText)) {
    return null;
  }
  const start = labelToCoord(startText.replace(/\$/g, ""));
  const end = labelToCoord(endText.replace(/\$/g, ""));
  if (
    !start
    || !end
    || start.row < 0
    || start.col < 0
    || end.row < start.row
    || end.col < start.col
    || end.row >= MAX_XLSX_ROWS
    || end.col >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Defined-name range ${JSON.stringify(expression)} has invalid or reversed bounds.`,
    );
  }
  return { sheetId, start, end };
}

function coreDefinedNamesToState(
  definedNames: readonly XlsxCoreDefinedNameRecord[],
  sheets: Record<string, Worksheet>,
  sheetOrder: readonly string[],
  warnings: WarningBag,
): Record<string, NamedRange> {
  const namedRanges: Record<string, NamedRange> = {};
  for (const definedName of definedNames) {
    if (definedName.name.toLowerCase().startsWith("_xl")) {
      warnings.add("named-ranges", "Reserved SpreadsheetML defined names are not imported as user names.");
      continue;
    }
    if (!isValidNamedRangeName(definedName.name)) {
      warnings.add("named-ranges", "An invalid workbook defined name was not imported.");
      continue;
    }
    const localSheetId = definedName.localSheetIndex === undefined
      ? undefined
      : sheetOrder[definedName.localSheetIndex];
    if (definedName.localSheetIndex !== undefined && !localSheetId) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Defined name ${JSON.stringify(definedName.name)} targets a missing local worksheet.`,
      );
    }
    const scope = localSheetId
      ? { kind: "worksheet" as const, sheetId: localSheetId }
      : { kind: "workbook" as const };
    const comment = definedName.comment?.trim();
    if ((comment?.length ?? 0) > 255) {
      warnings.add("named-ranges", "An overlong defined-name comment was not imported.");
    }
    if (definedName.hidden) {
      warnings.add("named-ranges", "Hidden defined names are imported as visible names.");
    }
    const parsedRange = parseDefinedNameRange(definedName.expression, sheets, localSheetId);
    const key = getNamedRangeStorageKey(definedName.name, scope);
    if (parsedRange) {
      const cellCount = (parsedRange.end.row - parsedRange.start.row + 1)
        * (parsedRange.end.col - parsedRange.start.col + 1);
      if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
        throw new XlsxWorkbookFormatError(
          "file-too-large",
          "An XLSX named range exceeds the supported expansion limit.",
        );
      }
      namedRanges[key] = {
        name: definedName.name,
        sheetId: parsedRange.sheetId,
        start: parsedRange.start,
        end: parsedRange.end,
        scope,
        ...(comment && comment.length <= 255 ? { comment } : {}),
      };
      continue;
    }
    const baseSheetId = localSheetId ?? sheetOrder[0];
    if (!baseSheetId) continue;
    if (/\[[^\]]+\]/.test(definedName.expression)) {
      warnings.add("external-links", "External references in defined names are preserved but remain unresolved.");
    }
    const baseCell = { row: 0, col: 0 };
    namedRanges[key] = {
      name: definedName.name,
      sheetId: baseSheetId,
      start: baseCell,
      end: baseCell,
      scope,
      refersTo: `=${normalizeSpreadsheetFormula(definedName.expression)}`,
      baseCell,
      ...(comment && comment.length <= 255 ? { comment } : {}),
    };
  }
  return namedRanges;
}

const SUBTOTAL_FUNCTIONS = new Map<number, NonNullable<SpreadsheetTableColumn["total"]>["function"]>([
  [101, "average"],
  [102, "countNums"],
  [103, "count"],
  [104, "max"],
  [105, "min"],
  [107, "stdDev"],
  [109, "sum"],
  [110, "var"],
]);

function inferStandardTableTotalFormula(
  formula: string | undefined,
): NonNullable<SpreadsheetTableColumn["total"]>["function"] | undefined {
  if (!formula) return undefined;
  const match = formula.match(
    /^SUBTOTAL\(\s*(10[1-9]|110)\s*,\s*(?:[\p{L}_\\][\p{L}\p{N}_.]*\s*)?\[[^\]]+\]\s*\)$/iu,
  );
  return match?.[1] ? SUBTOTAL_FUNCTIONS.get(Number(match[1])) : undefined;
}

function coreTableColumnToState(
  source: XlsxCoreTableRecord["columns"][number],
  index: number,
): SpreadsheetTableColumn {
  const inferredTotalFunction = source.totalFunction === "custom"
    ? inferStandardTableTotalFormula(source.totalFormula)
    : undefined;
  const customFormula = source.totalFormula
    ? `=${source.totalFormula}`
    : undefined;
  const total = inferredTotalFunction
    ? { function: inferredTotalFunction }
    : customFormula
    ? { function: "none" as const, customFormula }
    : source.totalFunction && source.totalFunction !== "none" && source.totalFunction !== "custom"
      ? { function: source.totalFunction }
      : undefined;
  return {
    id: `column_${index + 1}`,
    name: source.name,
    index,
    ...(source.calculatedFormula
      ? { calculatedFormula: `=${source.calculatedFormula}` }
      : {}),
    ...(total ? { total } : {}),
  };
}

function coreTablesToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  sheets: Record<string, Worksheet>,
  warnings: WarningBag,
): Record<string, SpreadsheetTable> {
  const result: Record<string, SpreadsheetTable> = {};
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    const stateSheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !stateSheet) return;
    (sheet.tables ?? []).forEach((table, tableIndex) => {
      const id = `xlsx-table-${sheetIndex + 1}-${tableIndex + 1}`;
      const filter = table.autoFilter
        ? coreAutoFilterToState(
            table.autoFilter,
            stateSheet,
            source.differentialStyles ?? [],
            warnings,
            sheet.name,
          )
        : undefined;
      result[id] = {
        id,
        name: table.name,
        sheetId,
        range: table.range,
        hasHeaders: table.hasHeaders,
        ...(table.showTotals ? { showTotals: true } : {}),
        style: {
          showHeaderRow: table.hasHeaders,
          showFilterButtons: table.showFilterButtons,
          bandedRows: table.style.bandedRows,
          bandedColumns: table.style.bandedColumns,
          firstColumn: table.style.firstColumn,
          lastColumn: table.style.lastColumn,
        },
        columns: table.columns.map(coreTableColumnToState),
        ...(filter && (Object.keys(filter.criteria).length > 0 || filter.sort)
          ? {
              filter: {
                criteria: filter.criteria,
                ...(filter.sort ? { sort: filter.sort } : {}),
              },
            }
          : {}),
      };
    });
  });
  return result;
}

function corePivotsToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  sheets: Record<string, Worksheet>,
  tables: Record<string, SpreadsheetTable>,
  warnings: WarningBag,
): {
  pivotSources: Record<string, PivotSource>;
  pivotTables: Record<string, PersistedSpreadsheetPivotTableV6>;
} {
  const pivotSources: Record<string, PivotSource> = {};
  const pivotTables: Record<string, PersistedSpreadsheetPivotTableV6> = {};
  const fieldIdsByCacheId = new Map<number, readonly (string | undefined)[]>();
  const cachesById = new Map<number, XlsxCorePivotCacheRecord>();
  const tablesByName = new Map(
    Object.values(tables).map((table) => [table.name.normalize("NFC").toLowerCase(), table]),
  );

  for (const cache of source.pivotCaches ?? []) {
    cachesById.set(cache.cacheId, cache);
    if (!cache.source) continue;
    const sourceId = `xlsx-pivot-source-${cache.cacheId}`;
    const sourceFields = cache.fields.filter((field) => field.databaseField !== false);
    if (cache.source.kind === "range") {
      const sheetId = sheetOrder[cache.source.sheetIndex];
      const width = cache.source.range.end.col - cache.source.range.start.col + 1;
      if (!sheetId || width !== sourceFields.length) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotCache ${cache.cacheId} field metadata does not match its worksheet source.`,
        );
      }
      const sourceFieldIds = sourceFields.map((_, index) => `${sourceId}:field:${index + 1}`);
      let sourceFieldIndex = 0;
      const fieldIds: Array<string | undefined> = cache.fields.map((field) => (
        field.databaseField === false ? undefined : sourceFieldIds[sourceFieldIndex++]
      ));
      cache.fields.forEach((field, index) => {
        if (fieldIds[index] || field.grouping?.baseFieldIndex === undefined) return;
        fieldIds[index] = fieldIds[field.grouping.baseFieldIndex];
      });
      pivotSources[sourceId] = {
        id: sourceId,
        kind: "range",
        revision: 1,
        refreshPolicy: "manual",
        sheetId,
        range: cache.source.range,
        fieldIds: sourceFieldIds,
      };
      fieldIdsByCacheId.set(cache.cacheId, fieldIds);
      continue;
    }

    const table = tablesByName.get(cache.source.tableName.normalize("NFC").toLowerCase());
    if (!table) {
      warnings.add(
        "pivot-tables",
        `PivotCache ${cache.cacheId} uses a named source that is not an imported worksheet table.`,
      );
      continue;
    }
    if (table.columns.length !== sourceFields.length) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `PivotCache ${cache.cacheId} field metadata does not match its table source.`,
      );
    }
    pivotSources[sourceId] = {
      id: sourceId,
      kind: "table",
      revision: 1,
      refreshPolicy: "manual",
      tableId: table.id,
    };
    let sourceFieldIndex = 0;
    const fieldIds: Array<string | undefined> = cache.fields.map((field) => (
      field.databaseField === false
        ? undefined
        : table.columns[sourceFieldIndex++]?.id
    ));
    cache.fields.forEach((field, index) => {
      if (fieldIds[index] || field.grouping?.baseFieldIndex === undefined) return;
      fieldIds[index] = fieldIds[field.grouping.baseFieldIndex];
    });
    fieldIdsByCacheId.set(cache.cacheId, fieldIds);
  }

  const fieldIdAt = (
    pivot: XlsxCorePivotTableRecord,
    fieldIds: readonly (string | undefined)[],
    index: number,
  ): string => {
    const fieldId = fieldIds[index];
    if (!fieldId) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `PivotTable ${JSON.stringify(pivot.name)} references a missing source field.`,
      );
    }
    return fieldId;
  };

  source.sheets.forEach((sourceSheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    const sheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !sheet) return;
    (sourceSheet.pivotTables ?? []).forEach((pivot, pivotIndex) => {
      const cache = cachesById.get(pivot.cacheId);
      const sourceId = `xlsx-pivot-source-${pivot.cacheId}`;
      const fieldIds = fieldIdsByCacheId.get(pivot.cacheId);
      if (!cache || !pivotSources[sourceId] || !fieldIds) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} uses an unsupported PivotCache source and was not imported.`,
          sourceSheet.name,
        );
        return;
      }
      if (pivot.fieldCount !== cache.fields.length) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotTable ${JSON.stringify(pivot.name)} field metadata does not match its PivotCache.`,
        );
      }
      if (pivot.unsupportedSemantics || pivot.dataFields.length !== pivot.dataFieldCount) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} contains unsupported semantic filters or measures and was not imported.`,
          sourceSheet.name,
        );
        return;
      }

      const groupingBody = (fieldIndex: number) => {
        const grouping = cache.fields[fieldIndex]?.grouping;
        return grouping?.range || grouping?.discreteItemIndexes ? grouping : undefined;
      };
      const groupedFieldIndexes = new Set([
        ...pivot.rowFieldIndexes,
        ...pivot.columnFieldIndexes,
      ].filter((fieldIndex) => groupingBody(fieldIndex)));
      if (
        pivot.reportFieldIndexes.some((fieldIndex) => groupingBody(fieldIndex))
        || pivot.filters.some((filter) => (
          (filter.kind === "report" || filter.kind === "axis")
          && groupedFieldIndexes.has(filter.fieldIndex)
        ))
        || pivot.dataFields.some((field) => (
          cache.fields[field.fieldIndex]?.databaseField === false
        ))
      ) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} filters or aggregates a grouped cache field in a form that is not imported yet.`,
          sourceSheet.name,
        );
        return;
      }

      const dateLevelsByFieldId = new Map<string, PivotDateGroupingLevel[]>();
      const numericGroupings: PivotNumericGroupingRule[] = [];
      const manualGroupings: PivotManualGroupingRule[] = [];
      let groupingUnsupported = false;
      for (const fieldIndex of groupedFieldIndexes) {
        const field = cache.fields[fieldIndex]!;
        const grouping = groupingBody(fieldIndex)!;
        const baseFieldIndex = grouping.baseFieldIndex;
        if (baseFieldIndex === undefined) {
          groupingUnsupported = true;
          break;
        }
        const baseFieldId = fieldIdAt(pivot, fieldIds, baseFieldIndex);
        if (grouping.range?.groupBy === "range") {
          if (numericGroupings.some((rule) => rule.fieldId === baseFieldId)) {
            groupingUnsupported = true;
            break;
          }
          numericGroupings.push({
            fieldId: baseFieldId,
            start: { kind: "number", value: grouping.range.startNumber! },
            end: { kind: "number", value: grouping.range.endNumber! },
            step: { kind: "number", value: grouping.range.interval! },
          });
          continue;
        }
        if (grouping.range) {
          const level: PivotDateGroupingLevel = grouping.range.groupBy === "years"
            ? "year"
            : grouping.range.groupBy === "quarters"
              ? "quarter"
              : grouping.range.groupBy === "months" ? "month" : "day";
          const levels = dateLevelsByFieldId.get(baseFieldId) ?? [];
          levels.push(level);
          dateLevelsByFieldId.set(baseFieldId, levels);
          continue;
        }

        const baseField = cache.fields[baseFieldIndex];
        const mapping = grouping.discreteItemIndexes;
        if (!baseField || !mapping) {
          groupingUnsupported = true;
          break;
        }
        const itemsByGroupIndex = new Map<number, CellValue[]>();
        mapping.forEach((groupItemIndex, baseItemIndex) => {
          const item = baseField.sharedItems[baseItemIndex];
          if (!item) return;
          const items = itemsByGroupIndex.get(groupItemIndex) ?? [];
          items.push(coreValueToCellValue(
            item.value,
            warnings,
            sourceSheet.name,
            source.dateSystem,
            false,
          ));
          itemsByGroupIndex.set(groupItemIndex, items);
        });
        const groups = [...itemsByGroupIndex]
          .filter(([, items]) => items.length >= 2)
          .map(([groupItemIndex, items], groupIndex) => {
            const nameValue = coreValueToCellValue(
              grouping.groupItems[groupItemIndex]?.value,
              warnings,
              sourceSheet.name,
              source.dateSystem,
              false,
            );
            return typeof nameValue === "string" && nameValue.trim()
              ? {
                  id: `xlsx-pivot-table-${sheetIndex + 1}-${pivotIndex + 1}:manual-group:${groupIndex + 1}`,
                  name: nameValue,
                  items,
                }
              : null;
          });
        if (groups.length === 0 || groups.some((group) => group === null)) {
          groupingUnsupported = true;
          break;
        }
        manualGroupings.push({
          fieldId: baseFieldId,
          fieldName: field.name,
          groups: groups.filter((group) => group !== null),
        });
      }
      const dateGroupings = [...dateLevelsByFieldId].map(([fieldId, levels]) => ({
        fieldId,
        levels,
      }));
      if (
        dateGroupings.some((rule) => !isSupportedPivotDateGroupingLevels(rule.levels))
        || new Set([
          ...dateGroupings.map((rule) => rule.fieldId),
          ...numericGroupings.map((rule) => rule.fieldId),
          ...manualGroupings.map((rule) => rule.fieldId),
        ]).size !== dateGroupings.length + numericGroupings.length + manualGroupings.length
      ) groupingUnsupported = true;

      const collapseAxisFields = (indexes: readonly number[]): string[] => {
        const result: string[] = [];
        for (const index of indexes) {
          const fieldId = fieldIdAt(pivot, fieldIds, index);
          if (result[result.length - 1] !== fieldId) result.push(fieldId);
        }
        if (new Set(result).size !== result.length) groupingUnsupported = true;
        return result;
      };
      const rowFieldIds = collapseAxisFields(pivot.rowFieldIndexes);
      const columnFieldIds = collapseAxisFields(pivot.columnFieldIndexes);
      if (groupingUnsupported) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} uses a grouped-field hierarchy outside the supported date, numeric, and manual subset.`,
          sourceSheet.name,
        );
        return;
      }

      const pivotTableId = `xlsx-pivot-table-${sheetIndex + 1}-${pivotIndex + 1}`;
      const measures: PivotMeasure[] = pivot.dataFields.map((dataField, measureIndex) => ({
        id: `${pivotTableId}:measure:${measureIndex + 1}`,
        sourceFieldId: fieldIdAt(pivot, fieldIds, dataField.fieldIndex),
        caption: dataField.name,
        summarizeBy: dataField.aggregation,
        ...(dataField.displayFormat ? { displayFormat: dataField.displayFormat } : {}),
        valueCalculation: { kind: dataField.valueCalculation ?? "normal" },
      }));
      if (measures.length === 0) {
        warnings.add(
          "pivot-tables",
          `PivotTable ${JSON.stringify(pivot.name)} has no supported measures and was not imported.`,
          sourceSheet.name,
        );
        return;
      }

      const coreFilters = [
        ...pivot.reportFieldIndexes.map((fieldIndex) => (
          pivot.filters.find((filter) => filter.kind === "report" && filter.fieldIndex === fieldIndex)
          ?? { kind: "report" as const, fieldIndex, mode: "exclude" as const, sharedItemIndexes: [] }
        )),
        ...pivot.filters.filter((filter) => filter.kind !== "report"),
      ];
      const filters: PivotFilter[] = coreFilters.map((filter, filterIndex) => {
        const id = `${pivotTableId}:filter:${filterIndex + 1}`;
        const fieldId = fieldIdAt(pivot, fieldIds, filter.fieldIndex);
        if (filter.kind === "label") {
          return {
            id,
            kind: "label",
            fieldId,
            operator: filter.operator,
            value: filter.value,
          };
        }
        if (filter.kind === "value") {
          const measure = measures[filter.measureIndex];
          if (!measure) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} value filter references a missing measure.`,
            );
          }
          return {
            id,
            kind: "value",
            fieldId,
            measureId: measure.id,
            operator: filter.operator,
            value: { kind: "number", value: filter.value },
            ...(filter.secondValue !== undefined
              ? { secondValue: { kind: "number" as const, value: filter.secondValue } }
              : {}),
          };
        }
        if (filter.kind === "rank") {
          const measure = measures[filter.measureIndex];
          if (!measure) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} rank filter references a missing measure.`,
            );
          }
          return {
            id,
            kind: "rank",
            fieldId,
            measureId: measure.id,
            direction: filter.direction,
            count: filter.count,
          };
        }
        const cacheField = cache.fields[filter.fieldIndex];
        if (!cacheField) {
          throw new XlsxWorkbookFormatError(
            "invalid-file",
            `PivotTable ${JSON.stringify(pivot.name)} filter references a missing cache field.`,
          );
        }
        const items = filter.sharedItemIndexes.map((itemIndex) => {
          const item = cacheField.sharedItems[itemIndex];
          if (!item) {
            throw new XlsxWorkbookFormatError(
              "invalid-file",
              `PivotTable ${JSON.stringify(pivot.name)} filter references a missing shared item.`,
            );
          }
          return coreValueToCellValue(
            item.value,
            warnings,
            sourceSheet.name,
            source.dateSystem,
            false,
          );
        });
        return filter.kind === "report"
          ? {
              id,
              kind: "items" as const,
              fieldId,
              mode: filter.mode,
              items,
            }
          : {
              id,
              kind: "axisItems" as const,
              fieldId,
              mode: filter.mode,
              items,
            };
      });

      const definition = createPersistedPivotDefinition({
        rowFieldIds,
        columnFieldIds,
        filters,
        measures,
        grandTotalMode: pivot.grandTotalMode,
        subtotals: [...new Set(pivot.subtotalFieldIndexes.map((index) => (
          fieldIdAt(pivot, fieldIds, index)
        )))].map((fieldId) => ({ fieldId, mode: "automatic" as const })),
        reportLayout: pivot.reportLayout,
        repeatItemLabels: false,
        dateGroupings,
        numericGroupings,
        manualGroupings,
        showItemsWithNoDataFieldIds: [...new Set(pivot.showItemsWithNoDataFieldIndexes.map((index) => (
          fieldIdAt(pivot, fieldIds, index)
        )))],
        sort: [...new Map(pivot.sort.map((rule) => [
          fieldIdAt(pivot, fieldIds, rule.fieldIndex),
          {
            fieldId: fieldIdAt(pivot, fieldIds, rule.fieldIndex),
            direction: rule.direction,
            by: rule.by.kind === "value"
              ? {
                  kind: "value" as const,
                  measureId: measures[rule.by.measureIndex]!.id,
                }
              : { kind: "label" as const },
          },
        ])).values()],
        style: pivot.style,
      });
      pivotTables[pivotTableId] = {
        id: pivotTableId,
        name: pivot.name,
        sourceId,
        sheetId,
        anchor: { ...pivot.location.start },
        definition,
        resultRevision: 1,
      };

      for (const key of Object.keys(sheet.cells)) {
        const cell = parseKey(key);
        if (
          cell.row >= pivot.location.start.row
          && cell.row <= pivot.location.end.row
          && cell.col >= pivot.location.start.col
          && cell.col <= pivot.location.end.col
        ) delete sheet.cells[key];
      }
      for (const [key, merge] of Object.entries(sheet.merges)) {
        if (
          merge.start.row <= pivot.location.end.row
          && merge.end.row >= pivot.location.start.row
          && merge.start.col <= pivot.location.end.col
          && merge.end.col >= pivot.location.start.col
        ) delete sheet.merges[key];
      }
    });
  });
  const usedSourceIds = new Set(
    Object.values(pivotTables).map((pivotTable) => pivotTable.sourceId),
  );
  for (const sourceId of Object.keys(pivotSources)) {
    if (!usedSourceIds.has(sourceId)) delete pivotSources[sourceId];
  }
  return { pivotSources, pivotTables };
}

function coreChartRangeToState(
  reference: XlsxCoreChartRangeReferenceRecord | undefined,
  sheetOrder: readonly string[],
): ChartRangeReference | undefined {
  if (!reference) return undefined;
  const sheetId = sheetOrder[reference.sheetIndex];
  return sheetId ? {
    sheetId,
    range: {
      start: { ...reference.range.start },
      end: { ...reference.range.end },
    },
  } : undefined;
}

function coreChartCellToState(
  reference: XlsxCoreChartCellReferenceRecord | undefined,
  sheetOrder: readonly string[],
): ChartCellReference | undefined {
  if (!reference) return undefined;
  const sheetId = sheetOrder[reference.sheetIndex];
  return sheetId ? {
    sheetId,
    cell: { row: reference.row, col: reference.col },
  } : undefined;
}

function coreChartTextToState(
  source: XlsxCoreChartTextRecord | undefined,
  sheetOrder: readonly string[],
): ChartTextSpec | undefined {
  if (!source) return undefined;
  const reference = coreChartCellToState(source.source, sheetOrder);
  return {
    ...(source.text ? { text: source.text } : {}),
    ...(reference ? { source: reference } : {}),
    ...(source.style ? { style: { ...source.style } } : {}),
  };
}

function coreChartAxisToState(
  source: XlsxCoreChartAxisRecord | undefined,
  sheetOrder: readonly string[],
): ChartAxisSpec | undefined {
  if (!source) return undefined;
  const { majorGridlines, minorGridlines, title, ...rest } = source;
  const mappedTitle = coreChartTextToState(title, sheetOrder);
  return {
    ...rest,
    ...(majorGridlines
      ? { majorGridlines: { ...majorGridlines } }
      : {}),
    ...(minorGridlines
      ? { minorGridlines: { ...minorGridlines } }
      : {}),
    ...(mappedTitle ? { title: mappedTitle } : {}),
  };
}

function coreChartsToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
  pivotTables: Readonly<Record<string, PersistedSpreadsheetPivotTableV6>>,
  warnings: WarningBag,
): Record<string, ChartSheetObject> {
  const result: Record<string, ChartSheetObject> = {};
  const normalizedPivotName = (value: string) => value.normalize("NFC").toLocaleLowerCase();
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    if (!sheetId) return;
    (sheet.charts ?? []).forEach((chart, chartIndex) => {
      const pivotTable = chart.pivotSource
        ? Object.values(pivotTables).find((candidate) => (
            normalizedPivotName(candidate.name)
              === normalizedPivotName(chart.pivotSource!.pivotTableName)
            && (
              chart.pivotSource!.sheetIndex === undefined
              || candidate.sheetId === sheetOrder[chart.pivotSource!.sheetIndex]
            )
          ))
        : undefined;
      if (chart.pivotSource && !pivotTable) {
        warnings.add(
          "charts",
          `A PivotChart targeting ${JSON.stringify(chart.pivotSource.pivotTableName)} could not be matched to an imported PivotTable.`,
          sheet.name,
        );
        return;
      }
      const id = `xlsx-chart-${sheetIndex + 1}-${chartIndex + 1}`;
      const sourceReference = pivotTable
        ? undefined
        : coreChartRangeToState(chart.source, sheetOrder);
      const categorySource = pivotTable ? undefined : coreChartRangeToState(
        chart.series[0]?.categorySource,
        sheetOrder,
      );
      const titleSource = coreChartCellToState(chart.titleSource, sheetOrder);
      const primaryCategoryAxis = coreChartAxisToState(
        chart.axes?.primaryCategory,
        sheetOrder,
      );
      const primaryValueAxis = coreChartAxisToState(
        chart.axes?.primaryValue,
        sheetOrder,
      );
      const secondaryCategoryAxis = coreChartAxisToState(
        chart.axes?.secondaryCategory,
        sheetOrder,
      );
      const secondaryValueAxis = coreChartAxisToState(
        chart.axes?.secondaryValue,
        sheetOrder,
      );
      const series = chart.series.map((candidate, seriesIndex): ChartSeriesSpec => {
        const nameSource = pivotTable
          ? undefined
          : coreChartCellToState(candidate.nameSource, sheetOrder);
        const valuesSource = pivotTable
          ? undefined
          : coreChartRangeToState(candidate.valuesSource, sheetOrder);
        const xValuesSource = pivotTable
          ? undefined
          : coreChartRangeToState(candidate.xValuesSource, sheetOrder);
        return {
          ...(pivotTable ? { sourceIndex: seriesIndex } : {}),
          ...(candidate.axisGroup === "secondary" ? { axisGroup: "secondary" as const } : {}),
          ...(candidate.chartType ? { chartType: candidate.chartType } : {}),
          ...(candidate.name ? { name: candidate.name } : {}),
          ...(nameSource ? { nameSource } : {}),
          ...(valuesSource ? { valuesSource } : {}),
          ...(xValuesSource ? { xValuesSource } : {}),
          ...(candidate.style ? { style: { ...candidate.style } } : {}),
        };
      });
      result[id] = {
        id,
        kind: "chart",
        name: chart.name,
        sheetId,
        anchor: {
          cell: { row: chart.anchor.row, col: chart.anchor.col },
          offsetX: chart.anchor.offsetX,
          offsetY: chart.anchor.offsetY,
          width: chart.anchor.width,
          height: chart.anchor.height,
        },
        zIndex: chart.zIndex,
        chart: normalizeChartSpec({
          type: chart.type,
          ...(pivotTable
            ? {
                pivotChart: true,
                source: {
                  kind: "pivotTableResult" as const,
                  orientation: "columns" as const,
                  pivotTableId: pivotTable.id,
                },
              }
            : sourceReference && chart.source
            ? {
                source: {
                  kind: "range",
                  sheetId: sourceReference.sheetId,
                  range: sourceReference.range,
                  orientation: chart.source.orientation,
                },
              }
            : {}),
          ...(categorySource ? { categorySource } : {}),
          series,
          ...(chart.title ? { title: chart.title } : {}),
          ...(titleSource || chart.titleOverlay || chart.titleStyle
            ? {
                titleOptions: {
                  ...(titleSource ? { source: titleSource } : {}),
                  ...(chart.titleOverlay ? { position: "overlay" as const } : {}),
                  ...(chart.titleStyle ? { style: { ...chart.titleStyle } } : {}),
                },
              }
            : {}),
          showTitle: chart.showTitle,
          showLegend: chart.showLegend,
          ...(chart.legendPosition || chart.legendOverlay !== undefined
            ? {
                legend: {
                  ...(chart.legendPosition ? { position: chart.legendPosition } : {}),
                  ...(chart.legendOverlay !== undefined ? { overlay: chart.legendOverlay } : {}),
                  ...(chart.legendStyle ? { style: { ...chart.legendStyle } } : {}),
                },
              }
            : {}),
          showCategoryAxis: chart.showCategoryAxis,
          showValueAxis: chart.showValueAxis,
          showGridlines: chart.showGridlines,
          dataLabels: !!chart.dataLabels,
          ...(chart.dataLabels ? { dataLabelOptions: { ...chart.dataLabels } } : {}),
          ...(
            primaryCategoryAxis
            || primaryValueAxis
            || secondaryCategoryAxis
            || secondaryValueAxis
            ? {
                axes: {
                  ...(primaryCategoryAxis ? { primaryCategory: primaryCategoryAxis } : {}),
                  ...(primaryValueAxis ? { primaryValue: primaryValueAxis } : {}),
                  ...(secondaryCategoryAxis
                    ? { secondaryCategory: secondaryCategoryAxis }
                    : {}),
                  ...(secondaryValueAxis ? { secondaryValue: secondaryValueAxis } : {}),
                },
              }
            : {}),
          ...(chart.categoryStyles
            ? { categoryStyles: chart.categoryStyles.map((style) => ({ ...style })) }
            : {}),
          ...(chart.chartAreaStyle || chart.plotAreaStyle
            ? {
                style: {
                  ...(chart.chartAreaStyle ? { chartArea: { ...chart.chartAreaStyle } } : {}),
                  ...(chart.plotAreaStyle ? { plotArea: { ...chart.plotAreaStyle } } : {}),
                },
              }
            : {}),
          ...(chart.blankCellMode || chart.includeHiddenRows !== undefined
            ? {
                dataOptions: {
                  ...(chart.blankCellMode ? { blankCellMode: chart.blankCellMode } : {}),
                  ...(chart.includeHiddenRows !== undefined
                    ? {
                        includeHiddenColumns: chart.includeHiddenRows,
                        includeFilteredRows: chart.includeHiddenRows,
                        includeHiddenRows: chart.includeHiddenRows,
                      }
                    : {}),
                },
              }
            : {}),
        }),
      };
    });
  });
  return result;
}

function coreImagesToState(
  source: XlsxCoreWorkbookRecord,
  sheetOrder: readonly string[],
): Record<string, ImageSheetObject> {
  const result: Record<string, ImageSheetObject> = {};
  source.sheets.forEach((sheet, sheetIndex) => {
    const sheetId = sheetOrder[sheetIndex];
    if (!sheetId) return;
    (sheet.images ?? []).forEach((image, imageIndex) => {
      const id = `xlsx-image-${sheetIndex + 1}-${imageIndex + 1}`;
      result[id] = {
        id,
        kind: "image",
        name: image.name,
        sheetId,
        anchor: {
          cell: { row: image.anchor.row, col: image.anchor.col },
          offsetX: image.anchor.offsetX,
          offsetY: image.anchor.offsetY,
          width: image.anchor.width,
          height: image.anchor.height,
        },
        zIndex: image.zIndex,
        image: {
          contentType: image.contentType,
          data: encodeBase64(image.data),
          ...(image.description ? { description: image.description } : {}),
          ...(image.title ? { title: image.title } : {}),
        },
      };
    });
  });
  return result;
}

function coreWorkbookToState(
  source: XlsxCoreWorkbookRecord,
  warnings: WarningBag,
): WorkbookDocument {
  const sheets: Record<string, Worksheet> = {};
  const sheetOrder: string[] = [];
  let rows = DEFAULT_ROWS;
  let cols = DEFAULT_COLS;
  source.sheets.forEach((sheet, index) => {
    const sheetId = `sheet-${index + 1}`;
    const mapped = coreWorksheetToWorksheet(
      sheet,
      sheetId,
      warnings,
      source.styles,
      source.differentialStyles ?? [],
      source.dateSystem,
    );
    sheets[sheetId] = mapped;
    sheetOrder.push(sheetId);
    rows = Math.max(rows, mapped.gridRows ?? DEFAULT_ROWS);
    cols = Math.max(cols, mapped.gridCols ?? DEFAULT_COLS);
  });
  const namedRanges = coreDefinedNamesToState(
    source.definedNames ?? [],
    sheets,
    sheetOrder,
    warnings,
  );
  source.sheets.forEach((sourceSheet, index) => {
    const sheetId = sheetOrder[index];
    const sheet = sheetId ? sheets[sheetId] : undefined;
    if (!sheetId || !sheet) return;
    if (sourceSheet.dataValidations?.length) {
      const rules = coreDataValidationsToState(
        sourceSheet.dataValidations,
        sheetId,
        sheets,
        namedRanges,
        warnings,
        sourceSheet.name,
      );
      if (rules?.length) sheet.dataValidationRules = rules;
    }
    if (sourceSheet.hyperlinks?.length) {
      applyCoreHyperlinksToState(
        sourceSheet.hyperlinks,
        sheetId,
        sheets,
        namedRanges,
        warnings,
        sourceSheet.name,
      );
    }
    if (sourceSheet.notes?.length) {
      applyCoreNotesToState(sourceSheet.notes, sheet);
    }
    if (sourceSheet.threadedComments?.length) {
      applyCoreThreadedCommentsToState(
        sourceSheet.threadedComments,
        source.commentPersons ?? [],
        sheet,
      );
    }
  });
  const tables = coreTablesToState(source, sheetOrder, sheets, warnings);
  const pivots = corePivotsToState(source, sheetOrder, sheets, tables, warnings);
  const sheetObjects = {
    ...coreChartsToState(
      source,
      sheetOrder,
      pivots.pivotTables,
      warnings,
    ),
    ...coreImagesToState(source, sheetOrder),
  };
  return {
    sheets,
    sheetOrder,
    config: { rows, cols },
    namedRanges,
    tables,
    pivotSources: pivots.pivotSources,
    pivotTables: pivots.pivotTables,
    sheetObjects,
    customColors: [...(source.customColors ?? [])],
  };
}

function cellValueToCore(value: CellValue): XlsxCoreCellValue | undefined {
  if (value === null) return undefined;
  if (typeof value === "string") return { kind: "string", value };
  if (typeof value === "boolean") return { kind: "boolean", value };
  if (isError(value)) return { kind: "error", value: value.type };
  return { kind: "number", value: numericToApproxNumber(value) };
}

function getDefaultTemporalFormat(cell: CellData): string | undefined {
  if (cell.source?.kind !== "temporal") return undefined;
  if (cell.source.temporalKind === "time") return "h:mm:ss";
  if (cell.source.temporalKind === "date-time") return "m/d/yyyy h:mm:ss";
  return "m/d/yyyy";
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

function exportCellBorder(sheet: Worksheet, row: number, col: number): XlsxCoreBorderRecord | undefined {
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

function cellToCoreStyle(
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
      ...(format.align ? { horizontal: format.align } : {}),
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
  const percentFormat = cell?.source?.kind === "number" && cell.source.isPercent
    ? cell.source.fractionDigits > 0
      ? `0.${"0".repeat(cell.source.fractionDigits)}%`
      : "0%"
    : undefined;
  const numberFormat = format?.displayFormat ?? (cell ? getDefaultTemporalFormat(cell) : undefined) ?? percentFormat;
  const protection = format && (
    format.locked !== undefined
    || format.hiddenFormula !== undefined
  ) ? {
      locked: format.locked !== false,
      hiddenFormula: format.hiddenFormula === true,
    } : undefined;
  return {
    ...(numberFormat ? { numberFormat } : {}),
    ...(font ? { font } : {}),
    ...(format?.bgColor ? { fillColor: format.bgColor } : {}),
    ...(alignment ? { alignment } : {}),
    ...(border ? { border } : {}),
    ...(protection ? { protection } : {}),
  };
}

class CoreStyleRegistry {
  readonly styles: XlsxCoreStyleRecord[] = [{}];
  private readonly indexByKey = new Map([[JSON.stringify({}), 0]]);

  add(style: XlsxCoreStyleRecord): number {
    const key = JSON.stringify(style);
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) return existing;
    const index = this.styles.length;
    this.styles.push(style);
    this.indexByKey.set(key, index);
    return index;
  }
}

class CoreDifferentialStyleRegistry {
  readonly styles: XlsxCoreStyleRecord[] = [];
  private readonly indexByKey = new Map<string, number>();

  add(style: XlsxCoreStyleRecord): number | undefined {
    if (Object.keys(style).length === 0) return undefined;
    const key = JSON.stringify(style);
    const existing = this.indexByKey.get(key);
    if (existing !== undefined) return existing;
    const index = this.styles.length;
    this.styles.push(style);
    this.indexByKey.set(key, index);
    return index;
  }

  addRequired(style: XlsxCoreStyleRecord): number {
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
  format: CellFormat,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreStyleRecord {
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
        ...(format.align ? { horizontal: format.align } : {}),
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
  return {
    ...(format.displayFormat ? { numberFormat: format.displayFormat } : {}),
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
  }
}

function stateConditionalFormatsToCore(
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
    const condition = stateConditionalConditionToCore(rule.condition, warnings, sheet.name);
    if (!condition) continue;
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

function stateCellToCore(
  cell: CellData,
  row: number,
  col: number,
  styleIndex: number,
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
  const isFormula = cell.source?.kind === "formula" || trimmedInput.startsWith("=");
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
      formula: cell.spill?.kind === "anchor"
        ? {
            kind: "dynamic-array",
            expression: trimmedInput.slice(1),
            reference: spillReference(row, col, cell.spill.width, cell.spill.height),
          }
        : { kind: "ordinary", expression: trimmedInput.slice(1) },
      ...(styleIndex > 0 ? { styleIndex } : {}),
    };
  }
  if (cell.spill?.kind === "anchor") {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Spill anchor ${cellReferenceForMessage(row, col)} has no formula expression.`,
    );
  }
  if (!value && styleIndex === 0) return null;
  return {
    row,
    col,
    ...(value ? { value } : {}),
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

function cellReferenceForMessage(row: number, col: number): string {
  return `row ${row + 1}, column ${col + 1}`;
}

function addUnsupportedExportWarnings(
  state: WorkbookDocument,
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

function stateChartRangeToCore(
  reference: ChartRangeReference,
  state: WorkbookDocument,
): XlsxCoreChartRangeReferenceRecord {
  const sheetIndex = state.sheetOrder.indexOf(reference.sheetId);
  if (sheetIndex < 0) {
    throw new XlsxWorkbookFormatError("invalid-file", "A chart range targets a missing worksheet.");
  }
  return {
    sheetIndex,
    range: {
      start: { ...reference.range.start },
      end: { ...reference.range.end },
    },
  };
}

function stateChartCellToCore(
  reference: ChartCellReference,
  state: WorkbookDocument,
): XlsxCoreChartCellReferenceRecord {
  const sheetIndex = state.sheetOrder.indexOf(reference.sheetId);
  if (sheetIndex < 0) {
    throw new XlsxWorkbookFormatError("invalid-file", "A chart text reference targets a missing worksheet.");
  }
  return { sheetIndex, row: reference.cell.row, col: reference.cell.col };
}

function stateChartTextToCore(
  source: ChartTextSpec | undefined,
  state: WorkbookDocument,
): XlsxCoreChartTextRecord | undefined {
  if (!source) return undefined;
  return {
    ...(source.text ? { text: source.text } : {}),
    ...(source.source ? { source: stateChartCellToCore(source.source, state) } : {}),
    ...(source.style ? { style: { ...source.style } } : {}),
  };
}

function stateChartAxisToCore(
  source: ChartAxisSpec | undefined,
  state: WorkbookDocument,
): XlsxCoreChartAxisRecord | undefined {
  if (!source) return undefined;
  const { majorGridlines, minorGridlines, title, ...rest } = source;
  const mappedTitle = stateChartTextToCore(title, state);
  return {
    ...rest,
    ...(majorGridlines ? { majorGridlines: { ...majorGridlines } } : {}),
    ...(minorGridlines ? { minorGridlines: { ...minorGridlines } } : {}),
    ...(mappedTitle ? { title: mappedTitle } : {}),
  };
}

function mergeChartSeriesStyles(
  legacy: ChartSeriesStyle | undefined,
  current: ChartSeriesStyle | undefined,
  color: string | undefined,
): XlsxCoreChartSeriesStyleRecord | undefined {
  if (!legacy && !current && !color) return undefined;
  const fill = legacy?.fill || current?.fill
    ? { ...legacy?.fill, ...current?.fill }
    : undefined;
  const line = legacy?.line || current?.line
    ? { ...legacy?.line, ...current?.line }
    : undefined;
  const marker = legacy?.marker || current?.marker
    ? {
        ...legacy?.marker,
        ...current?.marker,
        ...(legacy?.marker?.fill || current?.marker?.fill
          ? { fill: { ...legacy?.marker?.fill, ...current?.marker?.fill } }
          : {}),
        ...(legacy?.marker?.line || current?.marker?.line
          ? { line: { ...legacy?.marker?.line, ...current?.marker?.line } }
          : {}),
      }
    : undefined;
  return {
    ...(color || current?.color || legacy?.color
      ? { color: color ?? current?.color ?? legacy?.color }
      : {}),
    ...(fill ? { fill } : {}),
    ...(line ? { line } : {}),
    ...(marker ? { marker } : {}),
  };
}

function xlsxChartSeriesCombination(
  baseType: NonNullable<ChartSeriesSpec["chartType"]>,
  series: ChartSeriesSpec,
): { axisGroup: "primary" | "secondary"; type: NonNullable<ChartSeriesSpec["chartType"]> } | undefined {
  const type = series.chartType ?? baseType;
  const compatible = baseType === "pie" || baseType === "doughnut"
    ? type === baseType
    : baseType === "bar"
      ? type === "bar" || type === "line"
      : baseType === "scatter"
        ? type === "scatter"
        : type === "column" || type === "line" || type === "area" || type === "scatter";
  if (!compatible) return undefined;
  const requestedAxisGroup = series.axisGroup ?? "primary";
  if (baseType === "pie" || baseType === "doughnut") {
    return requestedAxisGroup === "primary" ? { axisGroup: "primary", type } : undefined;
  }
  if (type === "scatter" && baseType !== "scatter") {
    return requestedAxisGroup === "secondary" ? { axisGroup: "secondary", type } : undefined;
  }
  return { axisGroup: requestedAxisGroup, type };
}

function chartCellsToCoreRange(
  cells: readonly { row: number; col: number }[],
  sheetIndex: number,
): XlsxCoreChartRangeReferenceRecord | undefined {
  if (cells.length === 0) return undefined;
  const first = cells[0]!;
  const last = cells[cells.length - 1]!;
  const vertical = cells.every((cell, index) => (
    cell.col === first.col && cell.row === first.row + index
  ));
  const horizontal = cells.every((cell, index) => (
    cell.row === first.row && cell.col === first.col + index
  ));
  if (!vertical && !horizontal) return undefined;
  return {
    sheetIndex,
    range: {
      start: { ...first },
      end: { ...last },
    },
  };
}

function stateChartRecordToCore(
  object: ChartSheetObject,
  chart: ReturnType<typeof normalizeChartSpec>,
  chartType: XlsxCoreChartRecord["type"],
  source: NonNullable<XlsxCoreChartRecord["source"]>,
  series: readonly XlsxCoreChartSeriesRecord[],
  state: WorkbookDocument,
  warnings: WarningBag,
  sheetName: string,
  pivotSource?: NonNullable<XlsxCoreChartRecord["pivotSource"]>,
): XlsxCoreChartRecord {
  const labelPosition = chart.dataLabelOptions?.position;
  if (labelPosition === "auto" || labelPosition === "callout") {
    warnings.add("charts", "An unsupported data-label position was normalized during export.", sheetName);
  }
  const includeHiddenRows = chart.dataOptions?.includeHiddenRows ?? true;
  const includeHiddenColumns = chart.dataOptions?.includeHiddenColumns ?? true;
  const includeFilteredRows = chart.dataOptions?.includeFilteredRows ?? true;
  if (
    includeHiddenRows !== includeHiddenColumns
    || includeHiddenRows !== includeFilteredRows
  ) {
    warnings.add(
      "charts",
      "Excel uses one chart visibility flag for hidden and filtered data; the strictest setting was exported.",
      sheetName,
    );
  }
  const hasSecondarySeries = series.some((candidate) => candidate.axisGroup === "secondary");
  if (!hasSecondarySeries && (chart.axes?.secondaryCategory || chart.axes?.secondaryValue)) {
    warnings.add("charts", "Unused secondary-axis settings were not exported.", sheetName);
  }
  const primaryCategoryAxis = stateChartAxisToCore(chart.axes?.primaryCategory, state);
  const primaryValueAxis = stateChartAxisToCore(chart.axes?.primaryValue, state);
  const secondaryCategoryAxis = hasSecondarySeries
    ? stateChartAxisToCore(chart.axes?.secondaryCategory, state)
    : undefined;
  const secondaryValueAxis = hasSecondarySeries
    ? stateChartAxisToCore(chart.axes?.secondaryValue, state)
    : undefined;
  return {
    name: object.name,
    zIndex: object.zIndex,
    anchor: {
      row: object.anchor.cell.row,
      col: object.anchor.cell.col,
      offsetX: object.anchor.offsetX,
      offsetY: object.anchor.offsetY,
      width: object.anchor.width,
      height: object.anchor.height,
    },
    type: chartType,
    source,
    ...(pivotSource ? { pivotSource } : {}),
    series,
    ...(chart.title ? { title: chart.title } : {}),
    ...(chart.titleOptions?.source
      ? { titleSource: stateChartCellToCore(chart.titleOptions.source, state) }
      : {}),
    ...(chart.titleOptions?.position === "overlay" ? { titleOverlay: true } : {}),
    ...(chart.titleOptions?.style ? { titleStyle: { ...chart.titleOptions.style } } : {}),
    showTitle: chart.showTitle ?? true,
    showLegend: chart.showLegend ?? true,
    ...(chart.legend?.position ? { legendPosition: chart.legend.position } : {}),
    ...(chart.legend?.overlay !== undefined ? { legendOverlay: chart.legend.overlay } : {}),
    ...(chart.legend?.style ? { legendStyle: { ...chart.legend.style } } : {}),
    showCategoryAxis: chart.showCategoryAxis ?? true,
    showValueAxis: chart.showValueAxis ?? true,
    showGridlines: chart.showGridlines ?? true,
    ...(chart.dataLabels
      ? {
          dataLabels: {
            ...(labelPosition && labelPosition !== "auto" && labelPosition !== "callout"
              ? { position: labelPosition }
              : {}),
            ...(chart.dataLabelOptions?.showCategoryName !== undefined
              ? { showCategoryName: chart.dataLabelOptions.showCategoryName }
              : {}),
            ...(chart.dataLabelOptions?.showLegendKey !== undefined
              ? { showLegendKey: chart.dataLabelOptions.showLegendKey }
              : {}),
            ...(chart.dataLabelOptions?.showPercentage !== undefined
              ? { showPercentage: chart.dataLabelOptions.showPercentage }
              : {}),
            ...(chart.dataLabelOptions?.showSeriesName !== undefined
              ? { showSeriesName: chart.dataLabelOptions.showSeriesName }
              : {}),
            ...(chart.dataLabelOptions?.showValue !== undefined
              ? { showValue: chart.dataLabelOptions.showValue }
              : {}),
            ...(chart.dataLabelOptions?.numberFormat
              ? { numberFormat: chart.dataLabelOptions.numberFormat }
              : {}),
            ...(chart.dataLabelOptions?.separator !== undefined
              ? { separator: chart.dataLabelOptions.separator }
              : {}),
            ...(chart.dataLabelOptions?.style
              ? { style: { ...chart.dataLabelOptions.style } }
              : {}),
          },
        }
      : {}),
    ...(
      primaryCategoryAxis
      || primaryValueAxis
      || secondaryCategoryAxis
      || secondaryValueAxis
      ? {
          axes: {
            ...(primaryCategoryAxis ? { primaryCategory: primaryCategoryAxis } : {}),
            ...(primaryValueAxis ? { primaryValue: primaryValueAxis } : {}),
            ...(secondaryCategoryAxis ? { secondaryCategory: secondaryCategoryAxis } : {}),
            ...(secondaryValueAxis ? { secondaryValue: secondaryValueAxis } : {}),
          },
        }
      : {}),
    ...(chart.categoryStyles
      ? {
          categoryStyles: chart.categoryStyles.map((style) => (
            mergeChartSeriesStyles(undefined, style, style.color) ?? {}
          )),
        }
      : {}),
    ...(chart.style?.chartArea ? { chartAreaStyle: { ...chart.style.chartArea } } : {}),
    ...(chart.style?.plotArea ? { plotAreaStyle: { ...chart.style.plotArea } } : {}),
    ...(chart.dataOptions?.blankCellMode
      ? { blankCellMode: chart.dataOptions.blankCellMode }
      : {}),
    includeHiddenRows: includeHiddenRows && includeHiddenColumns && includeFilteredRows,
  };
}

function stateChartsToCore(
  hostSheetId: string,
  state: WorkbookDocument,
  warnings: WarningBag,
  pivotExportsById: ReadonlyMap<string, PreparedPivotExport>,
): XlsxCoreChartRecord[] {
  const hostSheet = state.sheets[hostSheetId];
  if (!hostSheet) return [];
  const objects = Object.values(state.sheetObjects ?? {})
    .filter((object): object is ChartSheetObject => (
      object.kind === "chart" && object.sheetId === hostSheetId
    ))
    .sort((left, right) => left.zIndex - right.zIndex || left.id.localeCompare(right.id));
  return objects.flatMap((object) => {
    const chart = normalizeChartSpec(object.chart);
    const chartType = chart.type ?? "column";
    if (chart.style?.palette?.length) {
      warnings.add("charts", "Custom chart palettes are not exported by this chart slice yet.", hostSheet.name);
    }
    if (
      chartType !== "scatter"
      && chart.axes?.primaryCategory?.axisType === "value"
    ) {
      warnings.add("charts", "A value category axis was normalized to a category axis.", hostSheet.name);
    }
    if (
      chartType !== "scatter"
      && chart.axes?.primaryCategory?.axisType !== "date"
      && (
        chart.axes?.primaryCategory?.majorUnit !== undefined
        || chart.axes?.primaryCategory?.minorUnit !== undefined
      )
    ) {
      warnings.add("charts", "Category-axis units require a date axis and were not exported.", hostSheet.name);
    }
    if (chart.pivotChart || chart.source?.kind === "pivotTableResult") {
      if (!chart.pivotChart || chart.source?.kind !== "pivotTableResult") {
        warnings.add(
          "charts",
          "An ordinary chart over a PivotTable result is not exported as a PivotChart.",
          hostSheet.name,
        );
        return [];
      }
      const prepared = pivotExportsById.get(chart.source.pivotTableId);
      const pivotSheetIndex = prepared
        ? state.sheetOrder.indexOf(prepared.pivotTable.sheetId)
        : -1;
      if (!prepared || !prepared.semanticExportSupported || pivotSheetIndex < 0) {
        warnings.add(
          "charts",
          "A PivotChart whose PivotTable could not be exported semantically was not exported.",
          hostSheet.name,
        );
        return [];
      }
      if (chartType === "scatter") {
        warnings.add("charts", "Scatter PivotCharts are not supported by Excel and were not exported.", hostSheet.name);
        return [];
      }
      const resolved = resolvePivotChartData(chart.source, {
        pivotTableId: prepared.id,
        sourceRevision: 0,
        resultRevision: prepared.pivotTable.resultRevision,
        sourceFields: prepared.resolvedSource.fields,
        result: prepared.result,
        semanticIndex: null,
        layout: prepared.layout,
        region: createPivotGeneratedRegion(
          prepared.pivotTable.sheetId,
          prepared.pivotTable.anchor,
          prepared.layout,
        ),
      }, numberBackend);
      if (!resolved || resolved.series.length === 0) {
        warnings.add("charts", "An empty PivotChart was not exported.", hostSheet.name);
        return [];
      }
      const firstValueCells = resolved.series[0]?.valueCells ?? [];
      if (firstValueCells.length !== resolved.categories.length) {
        warnings.add("charts", "A PivotChart with non-rectangular data was not exported.", hostSheet.name);
        return [];
      }
      const categoryCells = prepared.pivotTable.definition.rowFieldIds.length > 0
        ? firstValueCells.map((cell) => ({
            row: cell.row,
            col: prepared.pivotTable.anchor.col + prepared.layout.rowHeaderColumnCount - 1,
          }))
        : firstValueCells.map((cell) => ({
            row: prepared.pivotTable.anchor.row + prepared.layout.headerRowCount - 1,
            col: cell.col,
          }));
      const categorySource = chartCellsToCoreRange(categoryCells, pivotSheetIndex);
      if (!categorySource) {
        warnings.add("charts", "A PivotChart with non-contiguous category labels was not exported.", hostSheet.name);
        return [];
      }
      const series: XlsxCoreChartSeriesRecord[] = [];
      for (const [index, resolvedSeries] of resolved.series.entries()) {
        const spec = chart.series?.find((candidate) => candidate.sourceIndex === index);
        const combination = xlsxChartSeriesCombination(chartType, spec ?? { sourceIndex: index });
        const valuesSource = chartCellsToCoreRange(
          resolvedSeries.valueCells ?? [],
          pivotSheetIndex,
        );
        if (!combination || combination.type === "scatter" || !valuesSource) {
          warnings.add(
            "charts",
            "A PivotChart with an incompatible series or non-contiguous values was not exported.",
            hostSheet.name,
          );
          return [];
        }
        const style = mergeChartSeriesStyles(
          chart.seriesStyles?.[index],
          spec?.style,
          spec?.color,
        );
        series.push({
          ...(combination.axisGroup === "secondary" ? { axisGroup: "secondary" } : {}),
          ...(combination.type !== chartType ? { chartType: combination.type } : {}),
          name: spec?.name ?? resolvedSeries.name,
          categorySource,
          valuesSource,
          ...(style ? { style } : {}),
        });
      }
      if (
        series.some((candidate) => candidate.axisGroup === "secondary")
        && !series.some((candidate) => candidate.axisGroup !== "secondary")
      ) {
        warnings.add(
          "charts",
          "A PivotChart with only secondary-axis series was normalized to the primary axes during export.",
          hostSheet.name,
        );
        series.forEach((candidate, index) => {
          const { axisGroup: _axisGroup, ...primaryCandidate } = candidate;
          series[index] = primaryCandidate;
        });
      }
      const region = createPivotGeneratedRegion(
        prepared.pivotTable.sheetId,
        prepared.pivotTable.anchor,
        prepared.layout,
      );
      return [stateChartRecordToCore(
        object,
        chart,
        chartType,
        {
          sheetIndex: pivotSheetIndex,
          range: region.range,
          orientation: chart.source.orientation,
        },
        series,
        state,
        warnings,
        hostSheet.name,
        {
          sheetIndex: pivotSheetIndex,
          pivotTableName: prepared.pivotTable.name,
          formatId: 0,
        },
      )];
    }
    if (!chart.source || chart.source.kind !== "range") {
      warnings.add(
        "charts",
        "Charts without an ordinary range source are not exported by this chart slice yet.",
        hostSheet.name,
      );
      return [];
    }
    const sourceSheet = state.sheets[chart.source.sheetId];
    const sourceSheetIndex = state.sheetOrder.indexOf(chart.source.sheetId);
    if (!sourceSheet || sourceSheetIndex < 0) {
      throw new XlsxWorkbookFormatError("invalid-file", "A chart source targets a missing worksheet.");
    }
    const resolved = resolveRangeChartData(chart.source, {
      getCellData: (row, col) => sourceSheet.cells[cellKey(row, col)],
    });
    if (!resolved?.mapping || resolved.series.length === 0) {
      warnings.add("charts", "A chart with an empty source range was not exported.", hostSheet.name);
      return [];
    }
    const mapping = resolved.mapping;
    const inferredCategory = mapping.hasCategoryLabels
      ? chartCellsToCoreRange(
          mapping.categoryLabels.flatMap((label) => label.cell ? [label.cell] : []),
          sourceSheetIndex,
        )
      : undefined;
    const categorySource = chart.categorySource
      ? stateChartRangeToCore(chart.categorySource, state)
      : inferredCategory;
    const specs: readonly ChartSeriesSpec[] = chart.series ?? resolved.series.map((_, index) => ({
      sourceIndex: index,
    }));
    const combinations = specs.map((spec) => xlsxChartSeriesCombination(chartType, spec));
    if (combinations.some((combination) => !combination)) {
      warnings.add(
        "charts",
        "A chart with an incompatible series type or axis assignment was not exported.",
        hostSheet.name,
      );
      return [];
    }
    if (
      combinations.some((combination) => combination?.axisGroup === "secondary")
      && !combinations.some((combination) => combination?.axisGroup === "primary")
    ) {
      warnings.add(
        "charts",
        "A chart with only secondary-axis series was normalized to the primary axes during export.",
        hostSheet.name,
      );
      combinations.forEach((combination) => {
        if (combination) combination.axisGroup = "primary";
      });
    }
    for (const axisGroup of ["primary", "secondary"] as const) {
      const groupTypes = combinations.flatMap((combination) => (
        combination?.axisGroup === axisGroup ? [combination.type] : []
      ));
      if (groupTypes.includes("scatter") && groupTypes.some((type) => type !== "scatter")) {
        warnings.add(
          "charts",
          "Scatter and categorical series cannot share one XLSX axis group; the chart was not exported.",
          hostSheet.name,
        );
        return [];
      }
    }
    const series: XlsxCoreChartSeriesRecord[] = [];
    for (let index = 0; index < specs.length; index += 1) {
      const spec = specs[index]!;
      const combination = combinations[index]!;
      const sourceIndex = spec.sourceIndex ?? index;
      const valuesSource = spec.valuesSource
        ? stateChartRangeToCore(spec.valuesSource, state)
        : chartCellsToCoreRange(mapping.valueCells[sourceIndex] ?? [], sourceSheetIndex);
      const xValuesSource = combination.type === "scatter"
        ? spec.xValuesSource
          ? stateChartRangeToCore(spec.xValuesSource, state)
          : categorySource
        : undefined;
      if (!valuesSource || (combination.type === "scatter" && !xValuesSource)) {
        warnings.add("charts", "A chart series with non-contiguous data was not exported.", hostSheet.name);
        return [];
      }
      const inferredNameSource = mapping.hasSeriesLabels
        ? mapping.seriesLabels[sourceIndex]?.cell
        : undefined;
      const nameSource = spec.nameSource
        ? stateChartCellToCore(spec.nameSource, state)
        : inferredNameSource
          ? { sheetIndex: sourceSheetIndex, ...inferredNameSource }
          : undefined;
      const inferredName = resolved.series[sourceIndex]?.name;
      const style = mergeChartSeriesStyles(
        chart.seriesStyles?.[sourceIndex],
        spec.style,
        spec.color,
      );
      series.push({
        ...(combination.axisGroup === "secondary" ? { axisGroup: "secondary" } : {}),
        ...(combination.type !== chartType ? { chartType: combination.type } : {}),
        ...(spec.name ? { name: spec.name } : !nameSource && inferredName ? { name: inferredName } : {}),
        ...(nameSource ? { nameSource } : {}),
        ...(combination.type !== "scatter" && categorySource ? { categorySource } : {}),
        valuesSource,
        ...(xValuesSource ? { xValuesSource } : {}),
        ...(style ? { style } : {}),
      });
    }
    if (series.length === 0) {
      warnings.add("charts", "An empty chart was not exported.", hostSheet.name);
      return [];
    }
    return [stateChartRecordToCore(
      object,
      chart,
      chartType,
      {
        ...stateChartRangeToCore(chart.source, state),
        orientation: chart.source.orientation,
      },
      series,
      state,
      warnings,
      hostSheet.name,
    )];
  });
}

function stateImagesToCore(
  hostSheetId: string,
  state: WorkbookDocument,
): XlsxCoreImageRecord[] {
  return Object.values(state.sheetObjects ?? {})
    .filter((object): object is ImageSheetObject => (
      object.kind === "image" && object.sheetId === hostSheetId
    ))
    .sort((left, right) => left.zIndex - right.zIndex || left.id.localeCompare(right.id))
    .map((object) => {
      const data = decodeBase64(object.image.data);
      if (!data) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `Image ${JSON.stringify(object.name)} has an invalid base64 payload.`,
        );
      }
      return {
        name: object.name,
        zIndex: object.zIndex,
        anchor: {
          row: object.anchor.cell.row,
          col: object.anchor.cell.col,
          offsetX: object.anchor.offsetX,
          offsetY: object.anchor.offsetY,
          width: object.anchor.width,
          height: object.anchor.height,
        },
        contentType: object.image.contentType,
        data,
        ...(object.image.description ? { description: object.image.description } : {}),
        ...(object.image.title ? { title: object.image.title } : {}),
      };
    });
}

function stateTableFormulaToCore(formula: string, tableName: string): string {
  const trimmed = formula.trim();
  const expression = trimmed.startsWith("=") ? trimmed.slice(1) : trimmed;
  if (!expression) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(tableName)} contains an empty formula.`,
    );
  }
  return expression;
}

function serializeWorksheetFilterValue(value: WorksheetFilterValue): string {
  return typeof value === "boolean" ? (value ? "TRUE" : "FALSE") : String(value);
}

function escapeExcelFilterPattern(value: WorksheetFilterValue): string {
  return serializeWorksheetFilterValue(value).replace(/[~*?]/g, (character) => `~${character}`);
}

function stateFilterLeafToCoreCustom(
  criterion: WorksheetFilterLeafCriterion,
): XlsxCoreCustomFilterRecord | null {
  switch (criterion.type) {
    case "blank":
      return { operator: "equal", value: "" };
    case "nonBlank":
      return { operator: "notEqual", value: "" };
    case "equals":
    case "notEquals":
      return {
        operator: criterion.type === "equals" ? "equal" : "notEqual",
        value: escapeExcelFilterPattern(criterion.value),
      };
    case "contains":
    case "notContains":
      return {
        operator: criterion.type === "contains" ? "equal" : "notEqual",
        value: `*${escapeExcelFilterPattern(criterion.value)}*`,
      };
    case "beginsWith":
    case "notBeginsWith":
      return {
        operator: criterion.type === "beginsWith" ? "equal" : "notEqual",
        value: `${escapeExcelFilterPattern(criterion.value)}*`,
      };
    case "endsWith":
    case "notEndsWith":
      return {
        operator: criterion.type === "endsWith" ? "equal" : "notEqual",
        value: `*${escapeExcelFilterPattern(criterion.value)}`,
      };
    case "greaterThan":
    case "dateAfter":
      return { operator: "greaterThan", value: String(criterion.value) };
    case "greaterThanOrEqual":
    case "dateOnOrAfter":
      return { operator: "greaterThanOrEqual", value: String(criterion.value) };
    case "lessThan":
    case "dateBefore":
      return { operator: "lessThan", value: String(criterion.value) };
    case "lessThanOrEqual":
    case "dateOnOrBefore":
      return { operator: "lessThanOrEqual", value: String(criterion.value) };
    case "dateEquals":
      return { operator: "equal", value: String(criterion.value) };
    case "dateNotEquals":
      return { operator: "notEqual", value: String(criterion.value) };
    case "color":
      return null;
  }
}

function stateFilterColorStyle(
  target: "bgColor" | "textColor",
  color: string | undefined,
): XlsxCoreStyleRecord {
  if (!color) return {};
  return target === "bgColor"
    ? { fillColor: color }
    : { font: { color } };
}

function stateFilterCriterionToCore(
  criterion: WorksheetFilterCriterion,
  styleRegistry: CoreDifferentialStyleRegistry,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreFilterCriterionRecord | null {
  if (criterion.type === "oneOf") {
    return {
      kind: "values",
      values: criterion.values.map(serializeWorksheetFilterValue),
      includeBlank: criterion.includeBlank === true,
    };
  }
  if (criterion.type === "color") {
    return {
      kind: "color",
      target: criterion.target === "bgColor" ? "fill" : "font",
      differentialStyleIndex: styleRegistry.addRequired(
        stateFilterColorStyle(criterion.target, criterion.color),
      ),
    };
  }
  if (criterion.type === "compound") {
    const criteria = criterion.criteria.map(stateFilterLeafToCoreCustom);
    if (criteria.some((entry) => !entry)) {
      warnings.add(
        "tables-and-filters",
        "A compound color filter was not exported because SpreadsheetML cannot combine it with custom comparisons.",
        sheetName,
      );
      return null;
    }
    return {
      kind: "custom",
      join: criterion.operator,
      criteria: criteria as [XlsxCoreCustomFilterRecord, XlsxCoreCustomFilterRecord],
    };
  }
  const custom = stateFilterLeafToCoreCustom(criterion);
  return custom ? { kind: "custom", join: "and", criteria: [custom] } : null;
}

function stateAutoFilterToCore(
  filter: WorksheetFilter | NonNullable<SpreadsheetTable["filter"]>,
  range: XlsxCoreAutoFilterRecord["range"],
  styleRegistry: CoreDifferentialStyleRegistry,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreAutoFilterRecord {
  const columns = Object.entries(filter.criteria)
    .map(([key, criterion]) => ({ col: Number(key), criterion }))
    .filter(({ col }) => (
      Number.isInteger(col) && col >= range.start.col && col <= range.end.col
    ))
    .sort((left, right) => left.col - right.col)
    .flatMap(({ col, criterion }) => {
      const mapped = stateFilterCriterionToCore(
        criterion,
        styleRegistry,
        warnings,
        sheetName,
      );
      return mapped ? [{ col, criterion: mapped }] : [];
    });
  let sort: XlsxCoreAutoFilterRecord["sort"];
  if (filter.sort?.kind === "value") {
    sort = { kind: "value", col: filter.sort.col, order: filter.sort.order };
  } else if (filter.sort) {
    sort = {
      kind: "color",
      col: filter.sort.col,
      target: filter.sort.target === "bgColor" ? "fill" : "font",
      differentialStyleIndex: styleRegistry.addRequired(
        stateFilterColorStyle(filter.sort.target, filter.sort.color),
      ),
    };
  }
  return { range, columns, ...(sort ? { sort } : {}) };
}

function stateTableToCore(
  table: SpreadsheetTable,
  tableId: number,
  warnings: WarningBag,
  sheetName: string,
  differentialStyleRegistry: CoreDifferentialStyleRegistry,
): XlsxCoreTableRecord {
  if (!isValidSpreadsheetTableName(table.name) || table.name !== table.name.trim()) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(table.name)} has an invalid SpreadsheetML name.`,
    );
  }
  const style = normalizeSpreadsheetTableStyleOptions(undefined, table.style);
  if (table.hasHeaders && !style.showHeaderRow) {
    warnings.add(
      "tables-and-filters",
      "Hidden table header rows are exported as visible headers.",
      sheetName,
    );
  }
  const filterRange = {
    start: table.range.start,
    end: {
      row: table.range.end.row - (table.showTotals ? 1 : 0),
      col: table.range.end.col,
    },
  };
  return {
    id: tableId,
    name: table.name,
    range: table.range,
    hasHeaders: table.hasHeaders,
    showTotals: table.showTotals === true,
    showFilterButtons: table.hasHeaders && style.showFilterButtons,
    ...(table.hasHeaders && style.showFilterButtons
      ? {
          autoFilter: table.filter
            ? stateAutoFilterToCore(
                table.filter,
                filterRange,
                differentialStyleRegistry,
                warnings,
                sheetName,
              )
            : { range: filterRange, columns: [] },
        }
      : {}),
    columns: table.columns.map((column, index) => {
      const customFormula = column.total?.customFormula;
      return {
        id: index + 1,
        name: column.name,
        ...(column.calculatedFormula
          ? { calculatedFormula: stateTableFormulaToCore(column.calculatedFormula, table.name) }
          : {}),
        ...(customFormula
          ? {
              totalFunction: "custom" as const,
              totalFormula: stateTableFormulaToCore(customFormula, table.name),
            }
          : column.total
            ? { totalFunction: column.total.function }
            : {}),
      };
    }),
    style: {
      name: "TableStyleMedium2",
      firstColumn: style.firstColumn,
      lastColumn: style.lastColumn,
      bandedRows: style.bandedRows,
      bandedColumns: style.bandedColumns,
    },
  };
}

function quoteExcelSheetName(name: string): string {
  return `'${name.replace(/'/g, "''")}'`;
}

function absoluteRangeReference(namedRange: NamedRange): string {
  const start = `$${colToLetter(namedRange.start.col)}$${namedRange.start.row + 1}`;
  const end = `$${colToLetter(namedRange.end.col)}$${namedRange.end.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function stateDefinedNamesToCore(
  state: WorkbookDocument,
  warnings: WarningBag,
): XlsxCoreDefinedNameRecord[] {
  const sheetIndexById = new Map(state.sheetOrder.map((sheetId, index) => [sheetId, index]));
  const result: XlsxCoreDefinedNameRecord[] = [];
  for (const [, namedRange] of Object.entries(state.namedRanges ?? {})
    .sort(([left], [right]) => left.localeCompare(right))) {
    const scope = getNamedRangeScope(namedRange);
    const localSheetIndex = scope.kind === "worksheet"
      ? sheetIndexById.get(scope.sheetId)
      : undefined;
    if (
      !isValidNamedRangeName(namedRange.name)
      || namedRange.name.toLowerCase().startsWith("_xl")
      || namedRange.source
      || (scope.kind === "worksheet" && localSheetIndex === undefined)
      || (namedRange.comment?.length ?? 0) > 255
    ) {
      warnings.add(
        "named-ranges",
        "Invalid, generated, orphaned, and overlong-comment defined names are not exported.",
      );
      continue;
    }
    let expression: string;
    if (namedRange.refersTo !== undefined) {
      const formula = namedRange.refersTo.trim();
      expression = serializeSpreadsheetFormula(formula.startsWith("=") ? formula.slice(1) : formula);
      if (!expression) {
        warnings.add("named-ranges", "An empty defined-name formula was not exported.");
        continue;
      }
      if ((namedRange.baseCell?.row ?? 0) !== 0 || (namedRange.baseCell?.col ?? 0) !== 0) {
        warnings.add(
          "named-ranges",
          "A relative defined-name formula is exported using SpreadsheetML's A1 base context.",
        );
      }
      if (/\[[^\]]+\]/.test(expression)) {
        warnings.add("external-links", "External references in defined names are exported without linked workbook parts.");
      }
    } else if (namedRange.referenceError) {
      expression = "#REF!";
    } else {
      const sheet = state.sheets[namedRange.sheetId];
      if (!sheet) {
        warnings.add("named-ranges", "A named range targeting a missing worksheet was not exported.");
        continue;
      }
      if (
        !Number.isInteger(namedRange.start.row)
        || !Number.isInteger(namedRange.start.col)
        || !Number.isInteger(namedRange.end.row)
        || !Number.isInteger(namedRange.end.col)
        || namedRange.start.row < 0
        || namedRange.start.col < 0
        || namedRange.end.row < namedRange.start.row
        || namedRange.end.col < namedRange.start.col
        || namedRange.end.row >= MAX_XLSX_ROWS
        || namedRange.end.col >= MAX_XLSX_COLUMNS
      ) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `Named range ${JSON.stringify(namedRange.name)} has invalid bounds.`,
        );
      }
      const cellCount = (namedRange.end.row - namedRange.start.row + 1)
        * (namedRange.end.col - namedRange.start.col + 1);
      if (cellCount > MAX_XLSX_NAMED_RANGE_CELLS) {
        warnings.add("named-ranges", "A very large named range was not exported.");
        continue;
      }
      expression = `${quoteExcelSheetName(sheet.name)}!${absoluteRangeReference(namedRange)}`;
    }
    result.push({
      name: namedRange.name,
      expression,
      ...(localSheetIndex !== undefined ? { localSheetIndex } : {}),
      ...(namedRange.comment ? { comment: namedRange.comment } : {}),
    });
  }
  return result;
}

const STATE_DATA_VALIDATION_TYPES: Readonly<Record<
  DataValidationNumericMode,
  Exclude<XlsxCoreDataValidationType, "list" | "custom">
>> = {
  wholeNumber: "whole",
  decimal: "decimal",
  date: "date",
  time: "time",
  textLength: "textLength",
};

function limitDataValidationText(
  value: string | undefined,
  maximum: number,
  warnings: WarningBag,
  sheetName: string,
): string | undefined {
  if (value === undefined) return undefined;
  if (value.length <= maximum) return value;
  warnings.add(
    "data-validation",
    "An overlong data-validation title or message was truncated for XLSX.",
    sheetName,
  );
  return value.slice(0, maximum);
}

function absoluteSelectionRangeReference(range: {
  start: { row: number; col: number };
  end: { row: number; col: number };
}): string {
  if (
    !Number.isInteger(range.start.row)
    || !Number.isInteger(range.start.col)
    || !Number.isInteger(range.end.row)
    || !Number.isInteger(range.end.col)
    || range.start.row < 0
    || range.start.col < 0
    || range.end.row < range.start.row
    || range.end.col < range.start.col
    || range.end.row >= MAX_XLSX_ROWS
    || range.end.col >= MAX_XLSX_COLUMNS
  ) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      "A data-validation source range has invalid bounds.",
    );
  }
  const start = `$${colToLetter(range.start.col)}$${range.start.row + 1}`;
  const end = `$${colToLetter(range.end.col)}$${range.end.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function stateHyperlinksToCore(
  sheet: Worksheet,
  state: WorkbookDocument,
  warnings: WarningBag,
): XlsxCoreHyperlinkRecord[] {
  const result: XlsxCoreHyperlinkRecord[] = [];
  for (const [key, cell] of Object.entries(sheet.cells).sort(([left], [right]) => (
    left.localeCompare(right)
  ))) {
    const hyperlink = cell.hyperlink;
    if (!hyperlink) continue;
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
        "A hyperlink is attached to an invalid cell coordinate.",
      );
    }
    const metadata = {
      ...(hyperlink.tooltip !== undefined ? { tooltip: hyperlink.tooltip } : {}),
      ...(hyperlink.display !== undefined ? { display: hyperlink.display } : {}),
    };
    let target: Pick<XlsxCoreHyperlinkRecord, "externalTarget" | "location">;
    if (hyperlink.kind === "external") {
      if (!hyperlink.target || /[\u0000-\u001F\u007F]/.test(hyperlink.target)) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          "An external hyperlink has an invalid target.",
        );
      }
      target = {
        externalTarget: hyperlink.target,
        ...(hyperlink.location !== undefined
          ? { location: hyperlink.location.replace(/^#/, "") }
          : {}),
      };
    } else if (hyperlink.kind === "range") {
      const targetSheet = state.sheets[hyperlink.sheetId];
      if (!targetSheet) {
        warnings.add(
          "hyperlinks",
          "A hyperlink targeting a missing worksheet was not exported.",
          sheet.name,
        );
        continue;
      }
      target = {
        location: `${quoteExcelSheetName(targetSheet.name)}!${absoluteSelectionRangeReference(hyperlink.range)}`,
      };
    } else {
      if (!isValidNamedRangeName(hyperlink.name)) {
        warnings.add(
          "hyperlinks",
          "A hyperlink with an invalid named-range target was not exported.",
          sheet.name,
        );
        continue;
      }
      target = { location: hyperlink.name };
    }
    result.push({
      range: { start: { ...coord }, end: { ...coord } },
      ...target,
      ...metadata,
    });
  }
  return result;
}

function stateNotesToCore(sheet: Worksheet): XlsxCoreNoteRecord[] {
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

class CoreCommentPersonRegistry {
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

function stateThreadedCommentsToCore(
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

function stateDataValidationOperandToCore(
  operand: DataValidationOperand,
  formulaAnchor: { row: number; col: number } | undefined,
  targetAnchor: { row: number; col: number },
): string {
  if (operand.kind === "literal") return String(operand.value);
  const anchor = formulaAnchor ?? targetAnchor;
  return translateFormulaReferences(
    operand.formula,
    targetAnchor.row - anchor.row,
    targetAnchor.col - anchor.col,
  ).replace(/^=/, "");
}

function dataValidationFormulaRequiresX14(formula: string | undefined): boolean {
  return formula?.includes("!") === true;
}

function stateDataValidationListToCore(
  source: DataValidationListSource,
  currentSheetId: string,
  state: WorkbookDocument,
  warnings: WarningBag,
  sheetName: string,
): { formula: string; dialect: "standard" | "x14" } | null {
  if (source.kind === "literal") {
    if (source.values.some((value) => value.includes(",") || /[\r\n]/.test(value))) {
      warnings.add(
        "data-validation",
        "Validation-list items containing commas or line breaks cannot be represented in an XLSX literal list.",
        sheetName,
      );
      return null;
    }
    const formula = `"${source.values.map((value) => value.replace(/"/g, '""')).join(",")}"`;
    if (formula.length > MAX_XLSX_DATA_VALIDATION_LITERAL_LIST_LENGTH) {
      warnings.add(
        "data-validation",
        "A validation literal list exceeding Excel's 255-character limit was not exported.",
        sheetName,
      );
      return null;
    }
    return { formula, dialect: "standard" };
  }
  if (source.kind === "namedRange") {
    if (!isValidNamedRangeName(source.name)) {
      warnings.add("data-validation", "An invalid validation named-range source was not exported.", sheetName);
      return null;
    }
    return { formula: source.name, dialect: "standard" };
  }
  if (source.broken) {
    warnings.add("data-validation", "A validation source deleted by structural edits was not exported.", sheetName);
    return null;
  }
  const sourceSheet = state.sheets[source.sheetId];
  if (!sourceSheet) {
    warnings.add("data-validation", "A validation source worksheet is missing.", sheetName);
    return null;
  }
  const reference = absoluteSelectionRangeReference(source.range);
  return source.sheetId === currentSheetId
    ? { formula: reference, dialect: "standard" }
    : {
        formula: `${quoteExcelSheetName(sourceSheet.name)}!${reference}`,
        dialect: "x14",
      };
}

function stateDataValidationsToCore(
  sheet: Worksheet,
  state: WorkbookDocument,
  warnings: WarningBag,
): XlsxCoreDataValidationRecord[] {
  const normalized = normalizeDataValidationRules(sheet.dataValidationRules) ?? [];
  const result: XlsxCoreDataValidationRecord[] = [];
  for (const rule of normalized) {
    const first = rule.ranges[0]?.start;
    if (!first) continue;
    let type: XlsxCoreDataValidationType;
    let formula1: string;
    let formula2: string | undefined;
    let operator: DataValidationComparisonOperator | undefined;
    let dialect: "standard" | "x14" = "standard";
    let showDropDown = false;
    const condition = rule.condition;
    if (condition.kind === "list") {
      const list = stateDataValidationListToCore(
        condition.source,
        sheet.id,
        state,
        warnings,
        sheet.name,
      );
      if (!list) continue;
      type = "list";
      formula1 = list.formula;
      dialect = list.dialect;
      if (rule.presentation?.kind === "checkbox") {
        warnings.add(
          "data-validation",
          "Checkbox presentation is exported as ordinary Excel list validation.",
          sheet.name,
        );
      }
    } else if (condition.kind === "boolean") {
      type = "list";
      formula1 = '"TRUE,FALSE"';
      showDropDown = true;
      warnings.add(
        "data-validation",
        "Checkbox presentation is exported as TRUE/FALSE validation without an Excel cell control.",
        sheet.name,
      );
    } else if (condition.kind === "customFormula") {
      type = "custom";
      formula1 = translateFormulaReferences(
        condition.formula,
        first.row - condition.formulaAnchor.row,
        first.col - condition.formulaAnchor.col,
      ).replace(/^=/, "");
      dialect = dataValidationFormulaRequiresX14(formula1) ? "x14" : "standard";
    } else {
      type = STATE_DATA_VALIDATION_TYPES[condition.mode];
      operator = condition.operator;
      formula1 = stateDataValidationOperandToCore(
        condition.operand,
        condition.formulaAnchor,
        first,
      );
      formula2 = condition.operand2
        ? stateDataValidationOperandToCore(
            condition.operand2,
            condition.formulaAnchor,
            first,
          )
        : undefined;
      dialect = dataValidationFormulaRequiresX14(formula1)
        || dataValidationFormulaRequiresX14(formula2)
        ? "x14"
        : "standard";
    }
    const showInputMessage = !!rule.inputMessage;
    const showErrorMessage = rule.invalidBehavior !== "allow";
    if (!showErrorMessage && rule.errorMessage) {
      warnings.add(
        "data-validation",
        "An error message on an allow-invalid validation is not shown by Excel.",
        sheet.name,
      );
    }
    const promptTitle = limitDataValidationText(
      rule.inputMessage?.title,
      MAX_XLSX_DATA_VALIDATION_TITLE_LENGTH,
      warnings,
      sheet.name,
    );
    const prompt = limitDataValidationText(
      rule.inputMessage?.message,
      MAX_XLSX_DATA_VALIDATION_PROMPT_LENGTH,
      warnings,
      sheet.name,
    );
    const errorTitle = limitDataValidationText(
      rule.errorMessage?.title,
      MAX_XLSX_DATA_VALIDATION_TITLE_LENGTH,
      warnings,
      sheet.name,
    );
    const error = limitDataValidationText(
      rule.errorMessage?.message,
      MAX_XLSX_DATA_VALIDATION_ERROR_LENGTH,
      warnings,
      sheet.name,
    );
    result.push({
      ranges: rule.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
      dialect,
      type,
      ...(operator ? { operator } : {}),
      formula1,
      ...(formula2 ? { formula2 } : {}),
      allowBlank: rule.allowBlank,
      showDropDown,
      showInputMessage,
      showErrorMessage,
      errorStyle: rule.invalidBehavior === "warn" ? "warning" : "stop",
      ...(promptTitle !== undefined ? { promptTitle } : {}),
      ...(prompt !== undefined ? { prompt } : {}),
      ...(errorTitle !== undefined ? { errorTitle } : {}),
      ...(error !== undefined ? { error } : {}),
    });
  }
  return result;
}

interface CorePivotMaterializedCell {
  row: number;
  col: number;
  value: CellValue;
  displayFormat?: string;
}

interface CorePivotExportProjection {
  pivotCaches: XlsxCorePivotCacheRecord[];
  pivotTablesBySheet: Map<string, XlsxCorePivotTableRecord[]>;
  materializedCellsBySheet: Map<string, CorePivotMaterializedCell[]>;
  preparedById: Map<string, PreparedPivotExport>;
}

interface PreparedPivotExport {
  id: string;
  pivotTable: ReturnType<typeof restorePersistedSpreadsheetPivotTable>;
  resolvedSource: ResolvedPivotSource;
  effectiveFields: ResolvedPivotSource["fields"];
  effectiveRecords: ResolvedPivotSource["records"];
  effectiveDefinition: NormalizedPivotDefinition;
  cacheKey: string;
  layout: PivotTabularLayout;
  result: PivotResult;
  semanticExportSupported: boolean;
}

const CORE_PIVOT_NUMBER_FORMATS = new Set([
  "General",
  "0",
  "0.00",
  "#,##0",
  "#,##0.00",
  "0%",
  "0.00%",
  "0.00E+00",
  "# ?/?",
  "# ??/??",
  "mm-dd-yy",
  "h:mm",
  "h:mm:ss",
  "m/d/yy h:mm",
  "@",
]);

function pivotCoreValue(value: CellValue | undefined): XlsxCoreCellValue | undefined {
  return cellValueToCore(value ?? null);
}

function pivotCoreValueKey(value: XlsxCoreCellValue | undefined): string {
  return value ? `${value.kind}:${JSON.stringify(value.value)}` : "blank";
}

function pivotGroupingCacheKey(
  sourceId: string,
  definition: NormalizedPivotDefinition,
): string {
  return `${sourceId}\u0000${JSON.stringify({
    date: definition.dateGroupings,
    numeric: definition.numericGroupings,
    manual: definition.manualGroupings.map((rule) => ({
      fieldId: rule.fieldId,
      fieldName: rule.fieldName,
      groups: rule.groups.map((group) => ({
        id: group.id,
        name: group.name,
        items: group.items.map((item) => pivotCoreValueKey(pivotCoreValue(item))),
      })),
    })),
  })}`;
}

function isSemanticPivotExportSupported(
  definition: NormalizedPivotDefinition,
  resolvedSource: ResolvedPivotSource,
): boolean {
  const sourceFieldIds = new Set(resolvedSource.fields.map((field) => field.id));
  const rowFieldIds = new Set(definition.rowFieldIds);
  const columnFieldIds = new Set(definition.columnFieldIds);
  const axisFieldIds = new Set([...rowFieldIds, ...columnFieldIds]);
  const measureIds = new Set(definition.measures.map((measure) => measure.id));
  const groupedFieldIds = new Set([
    ...definition.dateGroupings.map((rule) => rule.fieldId),
    ...definition.numericGroupings.map((rule) => rule.fieldId),
    ...definition.manualGroupings.map((rule) => rule.fieldId),
  ]);
  return definition.measures.length > 0
    && definition.collapsedRowMemberIds.length === 0
    && definition.collapsedColumnMemberIds.length === 0
    && definition.dateGroupings.every((rule) => (
      axisFieldIds.has(rule.fieldId)
      && isSupportedPivotDateGroupingLevels(rule.levels)
    ))
    && definition.numericGroupings.every((rule) => axisFieldIds.has(rule.fieldId))
    && definition.manualGroupings.every((rule) => axisFieldIds.has(rule.fieldId))
    && definition.rowFieldIds.every((fieldId) => sourceFieldIds.has(fieldId))
    && definition.columnFieldIds.every((fieldId) => (
      sourceFieldIds.has(fieldId) && !rowFieldIds.has(fieldId)
    ))
    && definition.measures.every((measure) => (
      sourceFieldIds.has(measure.sourceFieldId)
      && (
        !measure.valueCalculation
        || measure.valueCalculation.kind === "normal"
        || measure.valueCalculation.kind === "percentOfGrandTotal"
        || measure.valueCalculation.kind === "percentOfRowTotal"
        || measure.valueCalculation.kind === "percentOfColumnTotal"
      )
    ))
    && definition.filters.every((filter) => (
      sourceFieldIds.has(filter.fieldId)
      && (
        (filter.kind === "items" && !axisFieldIds.has(filter.fieldId))
        || (
          filter.kind === "axisItems"
          && axisFieldIds.has(filter.fieldId)
          && !groupedFieldIds.has(filter.fieldId)
        )
        || (filter.kind === "label" && axisFieldIds.has(filter.fieldId))
        || (
          (filter.kind === "value" || filter.kind === "rank")
          && axisFieldIds.has(filter.fieldId)
          && measureIds.has(filter.measureId)
        )
      )
    ))
    && definition.subtotals.every((subtotal) => axisFieldIds.has(subtotal.fieldId))
    && definition.showItemsWithNoDataFieldIds.every((fieldId) => axisFieldIds.has(fieldId))
    && definition.sort.every((sort) => (
      axisFieldIds.has(sort.fieldId)
      && (sort.by.kind === "label" || measureIds.has(sort.by.measureId))
    ));
}

function statePivotsToCore(
  state: WorkbookDocument,
  warnings: WarningBag,
): CorePivotExportProjection {
  const materializedCellsBySheet = new Map<string, CorePivotMaterializedCell[]>();
  const pivotTablesBySheet = new Map<string, XlsxCorePivotTableRecord[]>();
  const prepared: PreparedPivotExport[] = [];
  const resolvedSources = new Map<string, ResolvedPivotSource | null>();
  const sheetIndexById = new Map(state.sheetOrder.map((sheetId, index) => [sheetId, index]));
  const grid = {
    rows: Math.max(
      DEFAULT_ROWS,
      state.config?.rows ?? 0,
      ...Object.values(state.sheets).map((sheet) => sheet.gridRows ?? 0),
    ),
    cols: Math.max(
      DEFAULT_COLS,
      state.config?.cols ?? 0,
      ...Object.values(state.sheets).map((sheet) => sheet.gridCols ?? 0),
    ),
  };
  const resolveSource = (sourceId: string): ResolvedPivotSource | null => {
    if (resolvedSources.has(sourceId)) return resolvedSources.get(sourceId) ?? null;
    const source = state.pivotSources?.[sourceId];
    if (!source) {
      resolvedSources.set(sourceId, null);
      return null;
    }
    try {
      const resolved = resolvePivotSource(source, {
        grid,
        hasSheet: (sheetId) => !!state.sheets[sheetId],
        getTable: (tableId) => state.tables?.[tableId],
        getCellData: (sheetId, row, col) => state.sheets[sheetId]?.cells[cellKey(row, col)],
      });
      resolvedSources.set(sourceId, resolved);
      return resolved;
    } catch {
      resolvedSources.set(sourceId, null);
      return null;
    }
  };
  const orderedPivotTables = Object.entries(state.pivotTables ?? {})
    .map(([id, persisted]) => ({ id, pivotTable: restorePersistedSpreadsheetPivotTable(persisted) }))
    .sort((left, right) => (
      (sheetIndexById.get(left.pivotTable.sheetId) ?? Number.MAX_SAFE_INTEGER)
      - (sheetIndexById.get(right.pivotTable.sheetId) ?? Number.MAX_SAFE_INTEGER)
      || left.pivotTable.anchor.row - right.pivotTable.anchor.row
      || left.pivotTable.anchor.col - right.pivotTable.anchor.col
      || left.id.localeCompare(right.id)
    ));
  for (const candidate of orderedPivotTables) {
    const destinationSheet = state.sheets[candidate.pivotTable.sheetId];
    const resolvedSource = resolveSource(candidate.pivotTable.sourceId);
    if (!destinationSheet || !resolvedSource) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} has a missing or invalid source and was not exported.`,
        destinationSheet?.name,
      );
      continue;
    }
    let layout: PivotTabularLayout;
    let result: PivotResult;
    let effectiveFields: ResolvedPivotSource["fields"];
    let effectiveRecords: ResolvedPivotSource["records"];
    let effectiveDefinition: NormalizedPivotDefinition;
    try {
      result = computePivotResult({
        fields: resolvedSource.fields,
        records: resolvedSource.records,
        definition: candidate.pivotTable.definition,
        ...(state.locale ? { locale: state.locale } : {}),
      });
      layout = computePivotTabularLayout({
        fields: resolvedSource.fields,
        definition: candidate.pivotTable.definition,
        result,
      });
      let grouped = materializePivotDateGroupings(
        resolvedSource,
        candidate.pivotTable.definition,
        numberBackend,
        state.locale,
      );
      grouped = materializePivotNumericGroupings(
        grouped,
        grouped.definition,
        numberBackend,
      );
      grouped = materializePivotManualGroupings(
        grouped,
        grouped.definition,
        numberBackend,
      );
      effectiveFields = grouped.fields;
      effectiveRecords = grouped.records;
      effectiveDefinition = grouped.definition;
    } catch {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} could not be recomputed for export.`,
        destinationSheet.name,
      );
      continue;
    }
    const endRow = candidate.pivotTable.anchor.row + layout.height - 1;
    const endCol = candidate.pivotTable.anchor.col + layout.width - 1;
    if (
      candidate.pivotTable.anchor.row < 0
      || candidate.pivotTable.anchor.col < 0
      || endRow >= MAX_XLSX_ROWS
      || endCol >= MAX_XLSX_COLUMNS
    ) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} is outside the XLSX grid and was not exported.`,
        destinationSheet.name,
      );
      continue;
    }
    const materialized = materializedCellsBySheet.get(candidate.pivotTable.sheetId) ?? [];
    for (const cell of layout.cells) {
      if (cell.value === null && !cell.displayFormat) continue;
      materialized.push({
        row: candidate.pivotTable.anchor.row + cell.offset.row,
        col: candidate.pivotTable.anchor.col + cell.offset.col,
        value: cell.value,
        ...(cell.displayFormat ? { displayFormat: cell.displayFormat } : {}),
      });
    }
    materializedCellsBySheet.set(candidate.pivotTable.sheetId, materialized);
    const semanticExportSupported = isSemanticPivotExportSupported(
      candidate.pivotTable.definition,
      resolvedSource,
    );
    if (!semanticExportSupported) {
      warnings.add(
        "pivot-tables",
        `PivotTable ${JSON.stringify(candidate.pivotTable.name)} uses semantics outside the supported export subset and was exported as materialized cells.`,
        destinationSheet.name,
      );
    } else if (candidate.pivotTable.definition.repeatItemLabels) {
      warnings.add(
        "pivot-tables",
        "Repeated PivotTable item labels are materialized but normalize to Excel's default label layout in the semantic definition.",
        destinationSheet.name,
      );
    }
    prepared.push({
      ...candidate,
      resolvedSource,
      effectiveFields,
      effectiveRecords,
      effectiveDefinition,
      cacheKey: pivotGroupingCacheKey(
        candidate.pivotTable.sourceId,
        candidate.pivotTable.definition,
      ),
      layout,
      result,
      semanticExportSupported,
    });
  }

  const supportedCacheKeys = [...new Set(
    prepared
      .filter((candidate) => candidate.semanticExportSupported)
      .map((candidate) => candidate.cacheKey),
  )].sort();
  const cacheByKey = new Map<string, {
    cache: XlsxCorePivotCacheRecord;
    fieldIndexById: Map<string, number>;
    sharedItemIndexByField: readonly ReadonlyMap<string, number>[];
  }>();
  const pivotCaches = supportedCacheKeys.map((cacheKey, cacheIndex) => {
    const representative = prepared.find((candidate) => (
      candidate.semanticExportSupported && candidate.cacheKey === cacheKey
    ))!;
    const sourceId = representative.pivotTable.sourceId;
    const source = state.pivotSources![sourceId]!;
    const connected = prepared.filter((candidate) => (
      candidate.semanticExportSupported && candidate.cacheKey === cacheKey
    ));
    const extraItemsByField = new Map<string, CellValue[]>();
    for (const candidate of connected) {
      for (const filter of candidate.effectiveDefinition.filters) {
        if (filter.kind !== "items" && filter.kind !== "axisItems") continue;
        const extras = extraItemsByField.get(filter.fieldId) ?? [];
        extras.push(...filter.items);
        extraItemsByField.set(filter.fieldId, extras);
      }
    }
    const resolved = representative.resolvedSource;
    const effectiveFields = representative.effectiveFields;
    const effectiveRecords = representative.effectiveRecords;
    const fieldIndexById = new Map(effectiveFields.map((field, index) => [field.id, index]));
    const coreValueForField = (
      field: ResolvedPivotSource["fields"][number],
      value: CellValue | undefined,
    ): XlsxCoreCellValue | undefined => {
      let normalized = value;
      if (field.dateGrouping) {
        normalized = getPivotDateGroupingMemberDisplayValue(field, value ?? null);
      }
      if (field.manualGrouping) {
        const groupId = getPivotManualGroupingMemberId(value ?? null);
        const group = groupId
          ? field.manualGrouping.groups.find((candidate) => candidate.id === groupId)
          : undefined;
        if (group) normalized = group.name;
      }
      if (
        (field.kind === "date" || field.kind === "date-time")
        && normalized
        && typeof normalized === "object"
        && "kind" in normalized
        && normalized.kind === "number"
      ) {
        return { kind: "date", value: serialToIso(numericToApproxNumber(normalized)) };
      }
      return pivotCoreValue(normalized);
    };
    const sharedItemIndexByField: Array<Map<string, number>> = [];
    const fields: XlsxCorePivotCacheRecord["fields"][number][] = [];
    for (const [effectiveFieldIndex, field] of effectiveFields.entries()) {
      const byKey = new Map<string, number>();
      const sharedItems: Array<{ value?: XlsxCoreCellValue }> = [];
      const add = (value: CellValue | undefined) => {
        const core = coreValueForField(field, value);
        const key = pivotCoreValueKey(core);
        if (byKey.has(key)) return;
        byKey.set(key, sharedItems.length);
        sharedItems.push(core ? { value: core } : {});
      };
      for (const record of effectiveRecords) add(record[field.id]);
      for (const value of extraItemsByField.get(field.id) ?? []) add(value);
      sharedItemIndexByField.push(byKey);
      const generated = effectiveFieldIndex >= resolved.fields.length;
      let grouping: XlsxCorePivotCacheRecord["fields"][number]["grouping"];
      if (field.dateGrouping) {
        const baseFieldIndex = fieldIndexById.get(field.dateGrouping.sourceFieldId)!;
        const siblingIndexes = effectiveFields.flatMap((candidate, index) => (
          candidate.dateGrouping?.sourceFieldId === field.dateGrouping!.sourceFieldId
            ? [index]
            : []
        ));
        const siblingPosition = siblingIndexes.indexOf(effectiveFieldIndex);
        const sourceValues = resolved.records
          .map((record) => record[field.dateGrouping!.sourceFieldId])
          .filter((value): value is Extract<CellValue, { kind: "number" }> => (
            !!value && typeof value === "object" && "kind" in value && value.kind === "number"
          ))
          .map((value) => numericToApproxNumber(value));
        const groupBy = field.dateGrouping.level === "year"
          ? "years" as const
          : field.dateGrouping.level === "quarter"
            ? "quarters" as const
            : field.dateGrouping.level === "month" ? "months" as const : "days" as const;
        grouping = {
          baseFieldIndex,
          ...(siblingPosition > 0
            ? { parentFieldIndex: siblingIndexes[siblingPosition - 1] }
            : {}),
          range: {
            groupBy,
            autoStart: true,
            autoEnd: true,
            ...(sourceValues.length > 0
              ? {
                  startDate: serialToIso(Math.min(...sourceValues)),
                  endDate: serialToIso(Math.max(...sourceValues)),
                }
              : {}),
            ...(groupBy === "days" ? { interval: 1 } : {}),
          },
          groupItems: sharedItems,
        };
      } else if (field.numericGrouping) {
        grouping = {
          baseFieldIndex: fieldIndexById.get(field.numericGrouping.sourceFieldId)!,
          range: {
            groupBy: "range",
            autoStart: false,
            autoEnd: false,
            startNumber: numericToApproxNumber(field.numericGrouping.start),
            endNumber: numericToApproxNumber(field.numericGrouping.end),
            interval: numericToApproxNumber(field.numericGrouping.step),
          },
          groupItems: sharedItems,
        };
      } else if (field.manualGrouping) {
        const baseFieldIndex = fieldIndexById.get(field.manualGrouping.sourceFieldId)!;
        const baseField = effectiveFields[baseFieldIndex]!;
        const baseSharedItems = fields[baseFieldIndex]!.sharedItems;
        const manualRule = representative.pivotTable.definition.manualGroupings.find((rule) => (
          rule.fieldId === field.manualGrouping!.sourceFieldId
        ))!;
        const groupNameByBaseItemKey = new Map(manualRule.groups.flatMap((group) => (
          group.items.map((item) => [
            pivotCoreValueKey(coreValueForField(baseField, item)),
            group.name,
          ] as const)
        )));
        grouping = {
          baseFieldIndex,
          discreteItemIndexes: baseSharedItems.map((item) => {
            const itemKey = pivotCoreValueKey(item.value);
            const groupedName = groupNameByBaseItemKey.get(itemKey);
            const targetKey = groupedName === undefined
              ? itemKey
              : pivotCoreValueKey({ kind: "string", value: groupedName });
            const targetIndex = byKey.get(targetKey);
            if (targetIndex === undefined) {
              throw new XlsxWorkbookFormatError(
                "invalid-file",
                "A manual PivotTable grouping item is missing from its grouped cache field.",
              );
            }
            return targetIndex;
          }),
          groupItems: sharedItems,
        };
      }
      fields.push({
        name: field.name,
        ...(generated ? { databaseField: false } : {}),
        sharedItems,
        ...(grouping ? { grouping } : {}),
      });
      if (generated && grouping?.baseFieldIndex !== undefined) {
        const baseField = fields[grouping.baseFieldIndex]!;
        fields[grouping.baseFieldIndex] = {
          ...baseField,
          grouping: {
            parentFieldIndex: effectiveFieldIndex,
            groupItems: [],
          },
        };
      }
    }
    const cache: XlsxCorePivotCacheRecord = {
      cacheId: cacheIndex + 1,
      source: source.kind === "range"
        ? {
            kind: "range",
            sheetIndex: sheetIndexById.get(source.sheetId)!,
            range: { start: { ...source.range.start }, end: { ...source.range.end } },
          }
        : {
            kind: "table",
            tableName: state.tables?.[source.tableId]?.name ?? "",
          },
      fields,
      refreshOnLoad: true,
      records: resolved.records.map((record) => (
        resolved.fields.map((field) => coreValueForField(field, record[field.id]))
      )),
    };
    cacheByKey.set(cacheKey, {
      cache,
      fieldIndexById,
      sharedItemIndexByField,
    });
    return cache;
  });

  for (const candidate of prepared) {
    if (!candidate.semanticExportSupported) continue;
    const projection = cacheByKey.get(candidate.cacheKey)!;
    const definition = candidate.effectiveDefinition;
    const measureIndexById = new Map(
      definition.measures.map((measure, index) => [measure.id, index]),
    );
    const fieldIndex = (fieldId: string): number => {
      const index = projection.fieldIndexById.get(fieldId);
      if (index === undefined) {
        throw new XlsxWorkbookFormatError("invalid-file", "A PivotTable field is missing from its source.");
      }
      return index;
    };
    const filters = definition.filters.map((filter) => {
      const index = fieldIndex(filter.fieldId);
      if (filter.kind === "label") {
        return {
          kind: "label" as const,
          fieldIndex: index,
          operator: filter.operator,
          value: filter.value,
        };
      }
      if (filter.kind === "value" || filter.kind === "rank") {
        const measureIndex = measureIndexById.get(filter.measureId);
        if (measureIndex === undefined) {
          throw new XlsxWorkbookFormatError(
            "invalid-file",
            "A PivotTable filter references a missing measure.",
          );
        }
        return filter.kind === "value"
          ? {
              kind: "value" as const,
              fieldIndex: index,
              measureIndex,
              operator: filter.operator,
              value: numericToApproxNumber(filter.value),
              ...(filter.secondValue !== undefined
                ? { secondValue: numericToApproxNumber(filter.secondValue) }
                : {}),
            }
          : {
              kind: "rank" as const,
              fieldIndex: index,
              measureIndex,
              direction: filter.direction,
              count: filter.count,
            };
      }
      if (filter.kind !== "items" && filter.kind !== "axisItems") {
        throw new XlsxWorkbookFormatError("invalid-file", "An unsupported PivotTable filter reached export.");
      }
      const sharedItems = projection.sharedItemIndexByField[index]!;
      return {
        kind: filter.kind === "items" ? "report" as const : "axis" as const,
        fieldIndex: index,
        mode: filter.mode,
        sharedItemIndexes: filter.items.map((item) => {
          const sharedIndex = sharedItems.get(pivotCoreValueKey(pivotCoreValue(item)));
          if (sharedIndex === undefined) {
            throw new XlsxWorkbookFormatError("invalid-file", "A PivotTable filter item is missing from its cache.");
          }
          return sharedIndex;
        }),
      };
    });
    const sheetPivotTables = pivotTablesBySheet.get(candidate.pivotTable.sheetId) ?? [];
    sheetPivotTables.push({
      name: candidate.pivotTable.name,
      cacheId: projection.cache.cacheId,
      fieldCount: candidate.effectiveFields.length,
      dataFieldCount: definition.measures.length,
      location: {
        start: { ...candidate.pivotTable.anchor },
        end: {
          row: candidate.pivotTable.anchor.row + candidate.layout.height - 1,
          col: candidate.pivotTable.anchor.col + candidate.layout.width - 1,
        },
      },
      rowFieldIndexes: definition.rowFieldIds.map(fieldIndex),
      columnFieldIndexes: definition.columnFieldIds.map(fieldIndex),
      reportFieldIndexes: definition.filters
        .filter((filter) => filter.kind === "items")
        .map((filter) => fieldIndex(filter.fieldId)),
      filters,
      dataFields: definition.measures.map((measure) => {
        const displayFormat = measure.displayFormat && CORE_PIVOT_NUMBER_FORMATS.has(measure.displayFormat)
          ? measure.displayFormat
          : undefined;
        if (measure.displayFormat && !displayFormat) {
          warnings.add(
            "pivot-tables",
            "A custom PivotTable measure format is preserved in materialized cells but uses General in the semantic definition.",
            state.sheets[candidate.pivotTable.sheetId]?.name,
          );
        }
        return {
          fieldIndex: fieldIndex(measure.sourceFieldId),
          name: measure.caption,
          aggregation: measure.summarizeBy,
          ...(displayFormat ? { displayFormat } : {}),
          valueCalculation: measure.valueCalculation?.kind === "percentOfGrandTotal"
            ? "percentOfGrandTotal"
            : measure.valueCalculation?.kind === "percentOfRowTotal"
              ? "percentOfRowTotal"
              : measure.valueCalculation?.kind === "percentOfColumnTotal"
                ? "percentOfColumnTotal"
                : "normal",
        };
      }),
      grandTotalMode: definition.grandTotalMode,
      subtotalFieldIndexes: definition.subtotals
        .filter((subtotal) => subtotal.mode === "automatic")
        .map((subtotal) => fieldIndex(subtotal.fieldId)),
      reportLayout: definition.reportLayout,
      showItemsWithNoDataFieldIndexes: definition.showItemsWithNoDataFieldIds.map(fieldIndex),
      sort: definition.sort.map((sort) => ({
        fieldIndex: fieldIndex(sort.fieldId),
        direction: sort.direction,
        by: sort.by.kind === "value"
          ? {
              kind: "value" as const,
              measureIndex: measureIndexById.get(sort.by.measureId)!,
            }
          : { kind: "label" as const },
      })),
      style: { ...definition.style },
    });
    pivotTablesBySheet.set(candidate.pivotTable.sheetId, sheetPivotTables);
  }
  return {
    pivotCaches,
    pivotTablesBySheet,
    materializedCellsBySheet,
    preparedById: new Map(prepared.map((candidate) => [candidate.id, candidate])),
  };
}

interface CoreOutlineExportDimension {
  outlineLevel?: number;
  hidden?: boolean;
  collapsed?: boolean;
}

function stateOutlineDimensionsToCore(
  groups: readonly WorksheetOutlineGroup[],
  axisLimit: number,
  warnings: WarningBag,
  sheetName: string,
): Map<number, CoreOutlineExportDimension> {
  const dimensions = new Map<number, CoreOutlineExportDimension>();
  let depthApproximated = false;
  for (const group of groups) {
    for (let index = group.start; index <= group.end; index += 1) {
      const dimension = dimensions.get(index) ?? {};
      const nextLevel = (dimension.outlineLevel ?? 0) + 1;
      if (nextLevel > 7) depthApproximated = true;
      dimension.outlineLevel = Math.min(7, nextLevel);
      if (group.collapsed) dimension.hidden = true;
      dimensions.set(index, dimension);
    }
    if (group.collapsed) {
      const summaryIndex = group.end + 1 < axisLimit
        ? group.end + 1
        : group.start > 0 ? group.start - 1 : group.end;
      const summary = dimensions.get(summaryIndex) ?? {};
      summary.collapsed = true;
      dimensions.set(summaryIndex, summary);
    }
  }
  if (depthApproximated) {
    warnings.add(
      "dimensions-approximated",
      "Worksheet outline depth beyond Excel's seven levels was flattened at level seven.",
      sheetName,
    );
  }
  return dimensions;
}

function stateWorksheetToCore(
  sheetId: string,
  sheet: Worksheet,
  tables: readonly XlsxCoreTableRecord[],
  state: WorkbookDocument,
  warnings: WarningBag,
  styleRegistry: CoreStyleRegistry,
  differentialStyleRegistry: CoreDifferentialStyleRegistry,
  commentPersonRegistry: CoreCommentPersonRegistry,
  pivotTables: readonly XlsxCorePivotTableRecord[],
  pivotCells: readonly CorePivotMaterializedCell[],
  pivotExportsById: ReadonlyMap<string, PreparedPivotExport>,
): XlsxCoreWorksheetRecord {
  const tabColor = normalizeDocumentColor(sheet.tabColor);
  const cells: XlsxCoreCellRecord[] = [];
  const cellKeys = new Set(Object.keys(sheet.cells));
  for (const key of Object.keys(sheet.borderEdges)) {
    const ref = parseBorderEdgeKey(key);
    if (!ref) continue;
    for (const owner of ["start", "end"] as const) {
      const coord = getOwnerCellForBorderEdge(ref, owner);
      if (coord && coord.row >= 0 && coord.col >= 0) cellKeys.add(cellKey(coord.row, coord.col));
    }
  }
  for (const key of cellKeys) {
    const coord = parseKey(key);
    if (!Number.isInteger(coord.row) || !Number.isInteger(coord.col)) {
      throw new XlsxWorkbookFormatError("invalid-file", "A workbook contains an invalid cell key.");
    }
    const cell = sheet.cells[key];
    const border = exportCellBorder(sheet, coord.row, coord.col);
    const styleIndex = styleRegistry.add(cellToCoreStyle(cell, border, warnings, sheet.name));
    const record = cell
      ? stateCellToCore(cell, coord.row, coord.col, styleIndex)
      : styleIndex > 0 ? { row: coord.row, col: coord.col, styleIndex } : null;
    if (record) cells.push(record);
  }
  const coreCellByKey = new Map(cells.map((cell) => [cellKey(cell.row, cell.col), cell]));
  const seenPivotCells = new Set<string>();
  for (const pivotCell of pivotCells) {
    const key = cellKey(pivotCell.row, pivotCell.col);
    if (seenPivotCells.has(key)) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        "PivotTable materialized output ranges overlap.",
      );
    }
    seenPivotCells.add(key);
    const value = pivotCoreValue(pivotCell.value);
    const styleIndex = pivotCell.displayFormat
      ? styleRegistry.add({ numberFormat: pivotCell.displayFormat })
      : 0;
    const existing = coreCellByKey.get(key);
    if (existing) {
      if (sheet.cells[key]) {
        throw new XlsxWorkbookFormatError(
          "invalid-file",
          `PivotTable materialized output overlaps cell ${cellReferenceForMessage(pivotCell.row, pivotCell.col)}.`,
        );
      }
      const combinedStyleIndex = pivotCell.displayFormat
        ? styleRegistry.add({
            ...(existing.styleIndex !== undefined
              ? styleRegistry.styles[existing.styleIndex]
              : {}),
            numberFormat: pivotCell.displayFormat,
          })
        : existing.styleIndex;
      const replacement: XlsxCoreCellRecord = {
        row: existing.row,
        col: existing.col,
        ...(value ? { value } : {}),
        ...(combinedStyleIndex !== undefined && combinedStyleIndex > 0
          ? { styleIndex: combinedStyleIndex }
          : {}),
      };
      cells[cells.indexOf(existing)] = replacement;
      coreCellByKey.set(key, replacement);
      continue;
    }
    if (!value && styleIndex === 0) continue;
    const record: XlsxCoreCellRecord = {
      row: pivotCell.row,
      col: pivotCell.col,
      ...(value ? { value } : {}),
      ...(styleIndex > 0 ? { styleIndex } : {}),
    };
    cells.push(record);
    coreCellByKey.set(key, record);
  }
  cells.sort((left, right) => left.row - right.row || left.col - right.col);
  const columnOutline = stateOutlineDimensionsToCore(
    sheet.columnGroups ?? [],
    MAX_XLSX_COLUMNS,
    warnings,
    sheet.name,
  );
  const columnIndexes = new Set([
    ...Object.keys(sheet.columnWidths),
    ...Object.keys(sheet.hiddenColumns ?? {}),
    ...columnOutline.keys(),
  ].map(Number));
  const columns = [...columnIndexes]
    .filter((col) => Number.isInteger(col) && col >= 0)
    .sort((left, right) => left - right)
    .map((col) => {
      const outline = columnOutline.get(col);
      return {
        min: col,
        max: col,
        ...(sheet.columnWidths[col] !== undefined
          ? { width: pixelsToExcelColumnWidth(sheet.columnWidths[col]!) }
          : {}),
        ...(sheet.hiddenColumns?.[col] || outline?.hidden ? { hidden: true } : {}),
        ...(outline?.outlineLevel ? { outlineLevel: outline.outlineLevel } : {}),
        ...(outline?.collapsed ? { collapsed: true } : {}),
      };
    });
  const rowOutline = stateOutlineDimensionsToCore(
    sheet.rowGroups ?? [],
    MAX_XLSX_ROWS,
    warnings,
    sheet.name,
  );
  const rowIndexes = new Set([
    ...Object.keys(sheet.rowHeights),
    ...Object.keys(sheet.hiddenRows ?? {}),
    ...Object.keys(sheet.filteredRows ?? {}),
    ...rowOutline.keys(),
  ].map(Number));
  const rows = [...rowIndexes]
    .filter((row) => Number.isInteger(row) && row >= 0)
    .sort((left, right) => left - right)
    .map((row) => {
      const outline = rowOutline.get(row);
      return {
        index: row,
        ...(sheet.rowHeights[row] !== undefined
          ? { height: pixelsToExcelRowHeight(sheet.rowHeights[row]!) }
          : {}),
        ...(sheet.hiddenRows?.[row] || sheet.filteredRows?.[row] || outline?.hidden
          ? { hidden: true }
          : {}),
        ...(outline?.outlineLevel ? { outlineLevel: outline.outlineLevel } : {}),
        ...(outline?.collapsed ? { collapsed: true } : {}),
      };
    });
  if (Object.keys(sheet.columnWidths).length > 0 || Object.keys(sheet.rowHeights).length > 0) {
    warnings.add(
      "dimensions-approximated",
      "Excel column widths and row heights are converted approximately.",
      sheet.name,
    );
  }
  const autoFilter = sheet.filters
    ? stateAutoFilterToCore(
        sheet.filters,
        sheet.filters.range,
        differentialStyleRegistry,
        warnings,
        sheet.name,
      )
    : undefined;
  const conditionalFormats = stateConditionalFormatsToCore(
    sheet,
    warnings,
    differentialStyleRegistry,
  );
  const dataValidations = stateDataValidationsToCore(sheet, state, warnings);
  const hyperlinks = stateHyperlinksToCore(sheet, state, warnings);
  const notes = stateNotesToCore(sheet);
  const threadedComments = stateThreadedCommentsToCore(sheet, commentPersonRegistry);
  const charts = stateChartsToCore(sheetId, state, warnings, pivotExportsById);
  const images = stateImagesToCore(sheetId, state);
  return {
    name: sheet.name,
    visibility: sheet.visibility === "hidden" ? "hidden" : "visible",
    ...(tabColor ? { tabColor } : {}),
    showGridlines: sheet.showGridlines !== false,
    frozenRows: sheet.frozenRows ?? 0,
    frozenColumns: sheet.frozenColumns ?? 0,
    columns,
    rows,
    cells,
    merges: Object.values(sheet.merges),
    ...(autoFilter ? { autoFilter } : {}),
    ...(tables.length > 0 ? { tables } : {}),
    ...(conditionalFormats.length > 0 ? { conditionalFormats } : {}),
    ...(dataValidations.length > 0 ? { dataValidations } : {}),
    ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
    ...(notes.length > 0 ? { notes } : {}),
    ...(threadedComments.length > 0 ? { threadedComments } : {}),
    ...(charts.length > 0 ? { charts } : {}),
    ...(images.length > 0 ? { images } : {}),
    ...(pivotTables.length > 0 ? { pivotTables } : {}),
    printSettings: normalizeWorksheetPrintSettings(sheet.printSettings),
    protection: normalizeWorksheetProtection(sheet.protection),
  };
}

function stateToCoreWorkbook(
  state: WorkbookDocument,
  warnings: WarningBag,
): XlsxCoreWorkbookRecord {
  if (state.sheetOrder.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  addUnsupportedExportWarnings(state, warnings);
  const exportedSheetIds = new Set(state.sheetOrder);
  const orphanedTable = Object.values(state.tables ?? {}).find((table) => (
    !exportedSheetIds.has(table.sheetId)
  ));
  if (orphanedTable) {
    throw new XlsxWorkbookFormatError(
      "invalid-file",
      `Table ${JSON.stringify(orphanedTable.name)} targets a missing worksheet.`,
    );
  }
  const styleRegistry = new CoreStyleRegistry();
  const differentialStyleRegistry = new CoreDifferentialStyleRegistry();
  const commentPersonRegistry = new CoreCommentPersonRegistry();
  const definedNames = stateDefinedNamesToCore(state, warnings);
  const customColors = normalizeDocumentCustomColors(state.customColors);
  const pivots = statePivotsToCore(state, warnings);
  let nextTableId = 1;
  const sheets = state.sheetOrder.map((sheetId) => {
    const sheet = state.sheets[sheetId];
    if (!sheet) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Workbook sheet ${JSON.stringify(sheetId)} is missing.`,
      );
    }
    const tables = Object.entries(state.tables ?? {})
      .filter(([, table]) => table.sheetId === sheetId)
      .sort(([leftKey, left], [rightKey, right]) => (
        left.range.start.row - right.range.start.row
        || left.range.start.col - right.range.start.col
        || leftKey.localeCompare(rightKey)
      ))
      .map(([, table]) => stateTableToCore(
        table,
        nextTableId++,
        warnings,
        sheet.name,
        differentialStyleRegistry,
      ));
    return stateWorksheetToCore(
      sheetId,
      sheet,
      tables,
      state,
      warnings,
      styleRegistry,
      differentialStyleRegistry,
      commentPersonRegistry,
      pivots.pivotTablesBySheet.get(sheetId) ?? [],
      pivots.materializedCellsBySheet.get(sheetId) ?? [],
      pivots.preparedById,
    );
  });
  return {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    ...(customColors.length > 0 ? { customColors } : {}),
    ...(commentPersonRegistry.values().length > 0
      ? { commentPersons: commentPersonRegistry.values() }
      : {}),
    styles: styleRegistry.styles,
    ...(differentialStyleRegistry.styles.length > 0
      ? { differentialStyles: differentialStyleRegistry.styles }
      : {}),
    sheets,
    ...(definedNames.length > 0 ? { definedNames } : {}),
    ...(pivots.pivotCaches.length > 0 ? { pivotCaches: pivots.pivotCaches } : {}),
  };
}

export async function parseXlsxWorkbook(
  input: ArrayBuffer | Uint8Array,
): Promise<ParsedXlsxWorkbook> {
  const decoded = await readXlsx(input);
  const warnings = new WarningBag();
  warnings.addAll(decoded.warnings);
  const document = coreWorkbookToState(decoded.workbook, warnings);
  return {
    document,
    state: document,
    warnings: warnings.values(),
  };
}

export async function serializeXlsxWorkbook(
  state: WorkbookDocument,
): Promise<SerializedXlsxWorkbook> {
  const warnings = new WarningBag();
  const workbook = stateToCoreWorkbook(state, warnings);
  return {
    bytes: await writeXlsx(workbook),
    warnings: warnings.values(),
  };
}
