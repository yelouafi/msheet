import {readXstringAttribute, readXstringText} from "./spreadsheetml-xstring";
import {tokenizeXml} from "./spreadsheetml-xml";
import { colToLetter, labelToCoord } from "./spreadsheet-primitives";
import {
  type XmlElementNode,
  type XmlStartElementToken,
  type XmlWriteAttribute,
  type XmlWriteNode,
} from "@msheet/ooxml";
import type {
  XlsxCoreConditionalFormatCondition,
  XlsxCoreConditionalFormatFormulaOperand,
  XlsxCoreConditionalFormatOperand,
  XlsxCoreConditionalFormatRuleRecord,
  XlsxCoreConditionalFormatIconSetId,
  XlsxCoreConditionalFormatIconSetThreshold,
  XlsxCoreConditionalFormatStop,
  XlsxCoreMergeRecord,
} from "./xlsx-core-records";
import {
  normalizeSpreadsheetFormula,
  serializeSpreadsheetFormula,
} from "./spreadsheetml-formulas";
import {
  resolveSpreadsheetMlColor,
  type SpreadsheetMlColorSpec,
  type SpreadsheetMlTheme,
} from "./spreadsheetml-theme";
import {
  XlsxWorkbookFormatError,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

const SPREADSHEETML_NAMESPACE =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const STRICT_SPREADSHEETML_NAMESPACE =
  "http://purl.oclc.org/ooxml/spreadsheetml/main";
const X14_NAMESPACE =
  "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM_NAMESPACE =
  "http://schemas.microsoft.com/office/excel/2006/main";
const X14_CONDITIONAL_FORMATS_EXTENSION_URI =
  "{78C0D931-6437-407D-A8EE-F0AAD7539E65}";
const X14_CONDITIONAL_FORMAT_RULE_ID_EXTENSION_URI =
  "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

export interface SpreadsheetMlConditionalFormatWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
  extensionUri?: string;
}

interface MutableConditionalValueObject {
  type?: string;
  value?: string;
  inclusive?: boolean;
}

interface MutableConditionalRule {
  type?: string;
  operator?: string;
  priority?: number;
  differentialStyleIndex?: number;
  stopIfTrue: boolean;
  text?: string;
  rank?: number;
  percent: boolean;
  bottom: boolean;
  aboveAverage: boolean;
  equalAverage: boolean;
  timePeriod?: string;
  formulas: string[];
  colorScaleValues: MutableConditionalValueObject[];
  colorScaleColors: SpreadsheetMlColorSpec[];
  dataBarValues: MutableConditionalValueObject[];
  dataBarColors: SpreadsheetMlColorSpec[];
  dataBarShowValue: boolean;
  dataBarHasUnsupportedOptions: boolean;
  hasIconSet: boolean;
  iconSetType?: string;
  iconSetValues: MutableConditionalValueObject[];
  iconSetShowValue: boolean;
  iconSetReverse: boolean;
  iconSetHasCustomIcons: boolean;
  hasUnsupportedExtension: boolean;
  extensionId?: string;
  hasUnsupportedAverageOptions: boolean;
}

interface MutableX14DataBarRule {
  id?: string;
  type?: string;
  priority?: number;
  dataBarSeen: boolean;
  values: MutableConditionalValueObject[];
  showValue: boolean;
  negativeColorSameAsPositive: boolean;
  negativeBorderColorSameAsPositive: boolean;
  axisPosition: string;
  border: boolean;
  gradient: boolean;
  direction: string;
  minLength: number;
  maxLength: number;
  fillColor?: SpreadsheetMlColorSpec;
  borderColor?: SpreadsheetMlColorSpec;
  negativeColor?: SpreadsheetMlColorSpec;
  negativeBorderColor?: SpreadsheetMlColorSpec;
  axisColor?: SpreadsheetMlColorSpec;
}

interface X14DataBarExtension {
  readonly id: string;
  readonly ranges: readonly XlsxCoreMergeRecord[];
  readonly negativeColorSameAsPositive: boolean;
  readonly negativeColor?: SpreadsheetMlColorSpec;
  readonly axisColor?: SpreadsheetMlColorSpec;
  readonly showValue: boolean;
  readonly hasUnsupportedOptions: boolean;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isParent(frame: ElementFrame | undefined, localName: string): boolean {
  return frame?.localName === localName && isSpreadsheetMlNamespace(frame.namespaceUri);
}

function attribute(token: XmlStartElementToken, localName: string): string | undefined {
  return readXstringAttribute(token, localName);
}

function parseBoolean(value: string | undefined, fallback: boolean): boolean {
  if (value === undefined) return fallback;
  if (value === "1" || value === "true") return true;
  if (value === "0" || value === "false") return false;
  return invalidFile(`SpreadsheetML contains an invalid boolean: ${JSON.stringify(value)}.`);
}

function parseUnsignedInteger(
  value: string | undefined,
  label: string,
  minimum: number = 0,
): number | undefined {
  if (value === undefined) return undefined;
  if (!/^[0-9]+$/.test(value)) invalidFile(`${label} must be an unsigned integer.`);
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed) || parsed < minimum) {
    invalidFile(`${label} is outside the supported range.`);
  }
  return parsed;
}

function parseFiniteNumber(value: string | undefined, label: string): number {
  if (value === undefined || value.trim() === "") invalidFile(`${label} is missing.`);
  const parsed = Number(value);
  if (!Number.isFinite(parsed)) invalidFile(`${label} must be a finite number.`);
  return parsed;
}

function parseColor(token: XmlStartElementToken): SpreadsheetMlColorSpec {
  const rgbText = attribute(token, "rgb");
  const rgb = rgbText?.trim() ?? "";
  if (rgbText !== undefined && !/^[0-9a-f]{6}([0-9a-f]{2})?$/i.test(rgb)) {
    invalidFile(`A conditional format contains an invalid RGB color: ${JSON.stringify(rgb)}.`);
  }
  const themeText = attribute(token, "theme");
  const indexedText = attribute(token, "indexed");
  const automaticText = attribute(token, "auto");
  const automatic = automaticText !== undefined && parseBoolean(automaticText, false);
  const sourceCount = Number(rgbText !== undefined)
    + Number(themeText !== undefined)
    + Number(indexedText !== undefined)
    + Number(automatic);
  if (sourceCount !== 1) invalidFile("A conditional-format color must define exactly one color source.");
  const tintText = attribute(token, "tint");
  let tint: number | undefined;
  if (tintText !== undefined) {
    tint = Number(tintText);
    if (!Number.isFinite(tint) || tint < -1 || tint > 1) {
      invalidFile("A conditional-format color tint must be between -1 and 1.");
    }
  }
  return {
    ...(rgb ? { rgb: `#${rgb.slice(-6).toLowerCase()}` } : {}),
    ...(themeText !== undefined
      ? { theme: parseUnsignedInteger(themeText, "A theme color index")! }
      : {}),
    ...(indexedText !== undefined
      ? { indexed: parseUnsignedInteger(indexedText, "An indexed color index")! }
      : {}),
    ...(automatic ? { automatic: true } : {}),
    ...(tint !== undefined ? { tint } : {}),
  };
}

function parseRange(reference: string): XlsxCoreMergeRecord {
  const columns = /^(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})$/i.exec(reference);
  const rows = /^(\$?[1-9]\d*):(\$?[1-9]\d*)$/.exec(reference);
  const explicit = columns ? `${columns[1]}1:${columns[2]}${MAX_XLSX_ROWS}`
    : rows ? `A${rows[1]}:XFD${rows[2]}` : reference;
  const [startText, endText = startText, extra] = explicit.split(":");
  if (
    extra !== undefined
    || !startText
    || !endText
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(startText)
    || !/^\$?[A-Z]{1,3}\$?[1-9]\d*$/i.test(endText)
  ) {
    return invalidFile(`A conditional-format range is invalid: ${JSON.stringify(reference)}.`);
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
    return invalidFile(`A conditional-format range is invalid: ${JSON.stringify(reference)}.`);
  }
  return { start, end };
}

function parseRanges(value: string | undefined): XlsxCoreMergeRecord[] {
  const references = value?.trim().split(/\s+/).filter(Boolean) ?? [];
  if (references.length === 0) invalidFile("A conditional-format group is missing its sqref range.");
  return references.map(parseRange);
}

function parseGuid(value: string | undefined, label: string): string {
  const trimmed = value?.trim() ?? "";
  if (!/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i.test(trimmed)) {
    invalidFile(`${label} is not a valid GUID.`);
  }
  return trimmed.toUpperCase();
}

function rangesEqual(
  left: readonly XlsxCoreMergeRecord[],
  right: readonly XlsxCoreMergeRecord[],
): boolean {
  if (left.length !== right.length) return false;
  const counts = new Map<string, number>();
  const key = (range: XlsxCoreMergeRecord) => (
    `${range.start.row},${range.start.col}:${range.end.row},${range.end.col}`
  );
  for (const range of left) counts.set(key(range), (counts.get(key(range)) ?? 0) + 1);
  for (const range of right) {
    const rangeKey = key(range);
    const count = counts.get(rangeKey) ?? 0;
    if (count === 0) return false;
    if (count === 1) counts.delete(rangeKey);
    else counts.set(rangeKey, count - 1);
  }
  return counts.size === 0;
}

function parseOperand(value: string | undefined): XlsxCoreConditionalFormatOperand {
  if (value === undefined || value.trim() === "") {
    return invalidFile("A conditional-format operand is missing.");
  }
  const trimmed = value.trim();
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(trimmed)) {
    const numeric = Number(trimmed);
    if (Number.isFinite(numeric)) return numeric;
  }
  return { kind: "formula", expression: normalizeSpreadsheetFormula(trimmed) };
}

function parseFormulaTextLiteral(value: string | undefined): string | undefined {
  const trimmed = value?.trim();
  if (!trimmed || !/^"(?:[^"]|"")*"$/.test(trimmed)) return undefined;
  return trimmed.slice(1, -1).replace(/""/g, '"');
}

function parseStop(
  source: MutableConditionalValueObject | undefined,
  fallback: "min" | "mid" | "max",
): XlsxCoreConditionalFormatStop {
  switch (source?.type) {
    case "min":
    case "autoMin":
      return { type: "min" };
    case "max":
    case "autoMax":
      return { type: "max" };
    case "num":
      return { type: "number", value: parseFiniteNumber(source.value, "A conditional-format number stop") };
    case "percent":
    case "percentile": {
      const value = parseFiniteNumber(
        source.value,
        `A conditional-format ${source.type} stop`,
      );
      if (value < 0 || value > 100) {
        invalidFile("Conditional-format percent and percentile stops must be between 0 and 100.");
      }
      return { type: source.type, value };
    }
    case "formula":
      if (!source?.value?.trim()) invalidFile("A conditional-format formula stop is empty.");
      return { type: "formula", expression: normalizeSpreadsheetFormula(source.value.trim()) };
    case undefined:
      return { type: fallback };
    default:
      return invalidFile(`A conditional-format value-object type is invalid: ${JSON.stringify(source?.type)}.`);
  }
}

const SUPPORTED_ICON_SET_IDS = new Set<XlsxCoreConditionalFormatIconSetId>([
  "3Arrows",
  "3ArrowsGray",
  "3TrafficLights1",
  "3TrafficLights2",
]);

function parseIconSetThreshold(
  source: MutableConditionalValueObject | undefined,
): XlsxCoreConditionalFormatIconSetThreshold {
  const inclusive = source?.inclusive !== false;
  switch (source?.type) {
    case "num":
      return {
        type: "number",
        value: parseOperand(source.value),
        inclusive,
      };
    case "percent":
    case "percentile": {
      const value = parseOperand(source.value);
      if (typeof value === "number" && (value < 0 || value > 100)) {
        invalidFile("Icon-set percent and percentile thresholds must be between 0 and 100.");
      }
      return { type: source.type, value, inclusive };
    }
    case "formula":
      if (!source.value?.trim()) invalidFile("An icon-set formula threshold is empty.");
      return {
        type: "formula",
        expression: normalizeSpreadsheetFormula(source.value.trim()),
        inclusive,
      };
    default:
      return invalidFile("An icon-set cutoff must be a number, percent, percentile, or formula.");
  }
}

const CELL_OPERATORS: Readonly<Record<string, Extract<
  XlsxCoreConditionalFormatCondition,
  { readonly type: "cellValue" }
>["operator"]>> = {
  equal: "equalTo",
  notEqual: "notEqualTo",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessThanOrEqual",
  between: "between",
  notBetween: "notBetween",
};

const RELATIVE_DATE_OPERATORS = new Set([
  "today", "yesterday", "tomorrow", "last7Days", "lastWeek", "thisWeek",
  "nextWeek", "lastMonth", "thisMonth", "nextMonth",
]);

function resolveRuleColor(
  source: SpreadsheetMlColorSpec | undefined,
  theme: SpreadsheetMlTheme | undefined,
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
): string {
  if (!source) invalidFile("A conditional-format color is missing.");
  const sink: SpreadsheetMlConditionalFormatWarningSink = {
    add(_code, message) {
      warnings.add(
        "conditional-formats",
        message.replace(/cell colors?/gi, "conditional-format colors"),
        sheetName,
      );
    },
  };
  const color = resolveSpreadsheetMlColor(source, theme, [], sink);
  if (!color) invalidFile("A conditional-format color could not be resolved.");
  return color;
}

function buildCondition(
  rule: MutableConditionalRule,
  theme: SpreadsheetMlTheme | undefined,
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
  extension?: X14DataBarExtension,
): XlsxCoreConditionalFormatCondition | null {
  switch (rule.type) {
    case "cellIs": {
      const operator = rule.operator ? CELL_OPERATORS[rule.operator] : undefined;
      if (!operator) invalidFile("A cell-value conditional-format rule has an invalid operator.");
      const expectedCount = operator === "between" || operator === "notBetween" ? 2 : 1;
      if (rule.formulas.length !== expectedCount) {
        invalidFile(`A cell-value conditional-format rule requires ${expectedCount} formula operand(s).`);
      }
      const textValue = operator === "equalTo"
        ? parseFormulaTextLiteral(rule.formulas[0])
        : undefined;
      if (textValue !== undefined) {
        return { type: "text", operator: "equalTo", value: textValue };
      }
      const value = parseOperand(rule.formulas[0]);
      return operator === "between" || operator === "notBetween"
        ? { type: "cellValue", operator, value, value2: parseOperand(rule.formulas[1]) }
        : { type: "cellValue", operator, value };
    }
    case "expression":
      if (rule.formulas.length !== 1 || !rule.formulas[0]?.trim()) {
        invalidFile("An expression conditional-format rule requires exactly one formula.");
      }
      return {
        type: "formula",
        expression: normalizeSpreadsheetFormula(rule.formulas[0].trim()),
      };
    case "containsText":
    case "notContainsText":
    case "beginsWith":
    case "endsWith": {
      if (rule.text === undefined) invalidFile("A text conditional-format rule is missing its text.");
      const operator = rule.type === "containsText"
        ? "contains"
        : rule.type === "notContainsText"
          ? "notContains"
          : rule.type;
      return { type: "text", operator, value: rule.text };
    }
    case "containsBlanks":
      return { type: "blank", operator: "blank" };
    case "notContainsBlanks":
      return { type: "blank", operator: "nonBlank" };
    case "containsErrors":
      return { type: "error", operator: "error" };
    case "notContainsErrors":
      return { type: "error", operator: "nonError" };
    case "duplicateValues":
      return { type: "duplicateValues", operator: "duplicate" };
    case "uniqueValues":
      return { type: "duplicateValues", operator: "unique" };
    case "top10": {
      const value = rule.rank ?? 10;
      if (!Number.isInteger(value) || value < 1 || (rule.percent && value > 100)) {
        invalidFile("A ranked-values conditional-format rule has an invalid rank.");
      }
      return {
        type: "rankedValues",
        direction: rule.bottom ? "bottom" : "top",
        mode: rule.percent ? "percent" : "count",
        value,
      };
    }
    case "aboveAverage":
      if (rule.hasUnsupportedAverageOptions) {
        warnings.add(
          "conditional-formats",
          "Standard-deviation conditional-format thresholds are not preserved.",
          sheetName,
        );
      }
      return {
        type: "averageValues",
        operator: rule.aboveAverage
          ? rule.equalAverage ? "atOrAboveAverage" : "aboveAverage"
          : rule.equalAverage ? "atOrBelowAverage" : "belowAverage",
      };
    case "timePeriod":
      if (!rule.timePeriod || !RELATIVE_DATE_OPERATORS.has(rule.timePeriod)) {
        invalidFile("A relative-date conditional-format rule has an invalid time period.");
      }
      return {
        type: "relativeDate",
        operator: rule.timePeriod as Extract<
          XlsxCoreConditionalFormatCondition,
          { readonly type: "relativeDate" }
        >["operator"],
      };
    case "colorScale": {
      const values = rule.colorScaleValues;
      const colors = rule.colorScaleColors;
      if ((values.length !== 2 && values.length !== 3) || colors.length !== values.length) {
        invalidFile("A color-scale conditional format must contain two or three matching stops and colors.");
      }
      const minColor = resolveRuleColor(colors[0], theme, warnings, sheetName);
      const maxColor = resolveRuleColor(colors[colors.length - 1], theme, warnings, sheetName);
      return values.length === 3
        ? {
            type: "colorScale",
            minColor,
            min: parseStop(values[0], "min"),
            midColor: resolveRuleColor(colors[1], theme, warnings, sheetName),
            mid: parseStop(values[1], "mid"),
            maxColor,
            max: parseStop(values[2], "max"),
          }
        : {
            type: "colorScale",
            minColor,
            min: parseStop(values[0], "min"),
            maxColor,
            max: parseStop(values[1], "max"),
          };
    }
    case "dataBar": {
      if (rule.dataBarValues.length !== 2 || rule.dataBarColors.length !== 1) {
        invalidFile("A data-bar conditional format must contain two stops and one color.");
      }
      if (
        rule.dataBarHasUnsupportedOptions
        || rule.hasUnsupportedExtension
        || extension?.hasUnsupportedOptions
      ) {
        warnings.add(
          "conditional-formats",
          "Advanced data-bar lengths, borders, gradients, directions, and axis positions are not preserved.",
          sheetName,
        );
      }
      const min = parseStop(rule.dataBarValues[0], "min");
      const max = parseStop(rule.dataBarValues[1], "max");
      if (min.type === "mid" || max.type === "mid") {
        invalidFile("A data-bar conditional format cannot use a middle stop.");
      }
      const color = resolveRuleColor(rule.dataBarColors[0], theme, warnings, sheetName);
      const negativeColor = extension?.negativeColorSameAsPositive
        ? color
        : extension?.negativeColor
          ? resolveRuleColor(extension.negativeColor, theme, warnings, sheetName)
          : undefined;
      const axisColor = extension?.axisColor
        ? resolveRuleColor(extension.axisColor, theme, warnings, sheetName)
        : undefined;
      return {
        type: "dataBar",
        color,
        ...(negativeColor ? { negativeColor } : {}),
        ...(axisColor ? { axisColor } : {}),
        min,
        max,
        showValue: extension?.showValue ?? rule.dataBarShowValue,
      };
    }
    case "iconSet":
      if (rule.iconSetHasCustomIcons) {
        warnings.add(
          "conditional-formats",
          "Custom icon-set images are not imported.",
          sheetName,
        );
        return null;
      }
      if (!SUPPORTED_ICON_SET_IDS.has(rule.iconSetType as XlsxCoreConditionalFormatIconSetId)) {
        warnings.add(
          "conditional-formats",
          `The ${rule.iconSetType ?? "unknown"} icon set is not supported and was not imported.`,
          sheetName,
        );
        return null;
      }
      if (rule.iconSetValues.length !== 3) {
        invalidFile("A three-icon conditional format must contain three value objects.");
      }
      const base = rule.iconSetValues[0];
      const baseValue = Number(base?.value);
      const baseIsRangeMinimum = base?.type === "min"
        || base?.type === "autoMin"
        || ((base?.type === "percent" || base?.type === "percentile")
          && Number.isFinite(baseValue)
          && baseValue === 0);
      if (!baseIsRangeMinimum) {
        warnings.add(
          "conditional-formats",
          "A custom lowest icon-set threshold was normalized to the range minimum.",
          sheetName,
        );
      }
      return {
        type: "iconSet",
        iconSet: rule.iconSetType as XlsxCoreConditionalFormatIconSetId,
        thresholds: [
          parseIconSetThreshold(rule.iconSetValues[1]),
          parseIconSetThreshold(rule.iconSetValues[2]),
        ],
        reverse: rule.iconSetReverse,
        showValue: rule.iconSetShowValue,
      };
    default:
      warnings.add(
        "conditional-formats",
        "An unsupported conditional-format rule type was not imported.",
        sheetName,
      );
      return null;
  }
}

function createMutableRule(token: XmlStartElementToken): MutableConditionalRule {
  const minLength = parseUnsignedInteger(attribute(token, "minLength"), "A data-bar minimum length");
  const maxLength = parseUnsignedInteger(attribute(token, "maxLength"), "A data-bar maximum length");
  return {
    type: attribute(token, "type"),
    operator: attribute(token, "operator"),
    priority: parseUnsignedInteger(attribute(token, "priority"), "A conditional-format priority", 1),
    differentialStyleIndex: parseUnsignedInteger(
      attribute(token, "dxfId"),
      "A differential-style index",
    ),
    stopIfTrue: parseBoolean(attribute(token, "stopIfTrue"), false),
    text: attribute(token, "text"),
    rank: parseUnsignedInteger(attribute(token, "rank"), "A conditional-format rank"),
    percent: parseBoolean(attribute(token, "percent"), false),
    bottom: parseBoolean(attribute(token, "bottom"), false),
    aboveAverage: parseBoolean(attribute(token, "aboveAverage"), true),
    equalAverage: parseBoolean(attribute(token, "equalAverage"), false),
    timePeriod: attribute(token, "timePeriod"),
    formulas: [],
    colorScaleValues: [],
    colorScaleColors: [],
    dataBarValues: [],
    dataBarColors: [],
    dataBarShowValue: true,
    dataBarHasUnsupportedOptions:
      (minLength !== undefined && minLength !== 10)
      || (maxLength !== undefined && maxLength !== 90),
    hasIconSet: false,
    iconSetValues: [],
    iconSetShowValue: true,
    iconSetReverse: false,
    iconSetHasCustomIcons: false,
    hasUnsupportedExtension: false,
    hasUnsupportedAverageOptions: (
      parseUnsignedInteger(
        attribute(token, "stdDev"),
        "A conditional-format standard-deviation threshold",
      ) ?? 0
    ) !== 0,
  };
}

function finishX14DataBarRule(
  rule: MutableX14DataBarRule,
  ranges: readonly XlsxCoreMergeRecord[],
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
): X14DataBarExtension | null {
  if (rule.priority !== undefined) {
    warnings.add(
      "conditional-formats",
      "A standalone x14 conditional-format rule is not imported.",
      sheetName,
    );
    return null;
  }
  if (rule.type !== "dataBar") return null;
  if (!rule.id) {
    warnings.add(
      "conditional-formats",
      "An unlinked x14 data-bar extension was ignored.",
      sheetName,
    );
    return null;
  }
  if (!rule.dataBarSeen || rule.values.length !== 2) {
    invalidFile("An x14 data-bar extension must contain exactly two value objects.");
  }
  if (rule.values[0]?.type === "max" || rule.values[0]?.type === "autoMax") {
    invalidFile("An x14 data-bar minimum uses an invalid value-object type.");
  }
  if (rule.values[1]?.type === "min" || rule.values[1]?.type === "autoMin") {
    invalidFile("An x14 data-bar maximum uses an invalid value-object type.");
  }
  const min = parseStop(rule.values[0], "min");
  const max = parseStop(rule.values[1], "max");
  if (min.type === "mid" || max.type === "mid") {
    invalidFile("An x14 data-bar extension cannot use a middle stop.");
  }
  if (rule.fillColor) {
    invalidFile("A linked x14 data-bar extension must not contain a fill color.");
  }
  if (rule.border !== !!rule.borderColor) {
    invalidFile("An x14 data-bar border color does not match its border setting.");
  }
  if (rule.negativeColorSameAsPositive === !!rule.negativeColor) {
    invalidFile("An x14 data-bar negative color does not match its color setting.");
  }
  const needsNegativeBorder = rule.border && !rule.negativeBorderColorSameAsPositive;
  if (needsNegativeBorder !== !!rule.negativeBorderColor) {
    invalidFile("An x14 data-bar negative border color does not match its border setting.");
  }
  const needsAxisColor = rule.axisPosition !== "none";
  if (needsAxisColor !== !!rule.axisColor) {
    invalidFile("An x14 data-bar axis color does not match its axis position.");
  }
  return {
    id: rule.id,
    ranges: ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
    negativeColorSameAsPositive: rule.negativeColorSameAsPositive,
    ...(rule.negativeColor ? { negativeColor: rule.negativeColor } : {}),
    ...(rule.axisColor ? { axisColor: rule.axisColor } : {}),
    showValue: rule.showValue,
    hasUnsupportedOptions:
      rule.minLength !== 0
      || rule.maxLength !== 100
      || rule.border
      || rule.gradient
      || rule.direction !== "context"
      || rule.axisPosition !== "automatic",
  };
}

function parseX14DataBarExtensions(
  bytes: Uint8Array,
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
): Map<string, X14DataBarExtension> {
  const result = new Map<string, X14DataBarExtension>();
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let collectionSeen = false;
  let currentGroup: {
    ranges?: XlsxCoreMergeRecord[];
    rules: MutableX14DataBarRule[];
  } | null = null;
  let currentRule: MutableX14DataBarRule | null = null;
  let currentValue: MutableConditionalValueObject | null = null;
  let capture: "formula" | "sqref" | null = null;
  let captureText = "";

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (capture) captureText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (
        capture === "formula"
        && ended?.localName === "f"
        && ended.namespaceUri === XM_NAMESPACE
      ) {
        if (!currentValue) invalidFile("An x14 data-bar formula is outside a value object.");
        currentValue.value = readXstringText(ended, captureText);
        capture = null;
        captureText = "";
      } else if (
        capture === "sqref"
        && ended?.localName === "sqref"
        && ended.namespaceUri === XM_NAMESPACE
      ) {
        if (!currentGroup || currentGroup.ranges) {
          invalidFile("An x14 conditional-format range is duplicated or misplaced.");
        }
        currentGroup.ranges = parseRanges(captureText);
        capture = null;
        captureText = "";
      } else if (
        ended?.localName === "cfvo"
        && ended.namespaceUri === X14_NAMESPACE
      ) {
        currentValue = null;
      } else if (
        ended?.localName === "cfRule"
        && ended.namespaceUri === X14_NAMESPACE
        && currentRule
      ) {
        if (!currentGroup) {
          invalidFile("An x14 conditional-format rule is outside its range group.");
        }
        currentGroup.rules.push(currentRule);
        currentRule = null;
      } else if (
        ended?.localName === "conditionalFormatting"
        && ended.namespaceUri === X14_NAMESPACE
        && currentGroup
      ) {
        if (!currentGroup.ranges) {
          invalidFile("An x14 conditional-format group is missing its sqref range.");
        }
        for (const rule of currentGroup.rules) {
          const extension = finishX14DataBarRule(rule, currentGroup.ranges, warnings, sheetName);
          if (!extension) continue;
          if (result.has(extension.id)) {
            invalidFile("A worksheet contains duplicate x14 conditional-format GUIDs.");
          }
          result.set(extension.id, extension);
        }
        currentGroup = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    const extensionUri = (
      isSpreadsheetMlNamespace(token.name.namespaceUri)
      && token.name.localName === "ext"
    ) ? attribute(token, "uri") : undefined;
    const insideConditionalFormatsExtension = stack.some((frame) => (
      frame.extensionUri === X14_CONDITIONAL_FORMATS_EXTENSION_URI
    ));

    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "worksheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The worksheet part has an invalid root element.");
      }
      rootSeen = true;
    } else if (
      token.name.localName === "conditionalFormattings"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.extensionUri === X14_CONDITIONAL_FORMATS_EXTENSION_URI
    ) {
      if (collectionSeen) {
        invalidFile("A worksheet contains duplicate x14 conditional-format collections.");
      }
      collectionSeen = true;
    } else if (
      token.name.localName === "conditionalFormatting"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.localName === "conditionalFormattings"
      && parent.namespaceUri === X14_NAMESPACE
      && insideConditionalFormatsExtension
    ) {
      if (currentGroup) invalidFile("x14 conditional-format groups must not be nested.");
      currentGroup = { rules: [] };
    } else if (
      token.name.localName === "cfRule"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.localName === "conditionalFormatting"
      && parent.namespaceUri === X14_NAMESPACE
      && currentGroup
    ) {
      if (currentRule) invalidFile("x14 conditional-format rules must not be nested.");
      const idText = attribute(token, "id");
      currentRule = {
        ...(idText ? { id: parseGuid(idText, "An x14 conditional-format rule id") } : {}),
        type: attribute(token, "type"),
        priority: parseUnsignedInteger(
          attribute(token, "priority"),
          "An x14 conditional-format priority",
          1,
        ),
        dataBarSeen: false,
        values: [],
        showValue: true,
        negativeColorSameAsPositive: false,
        negativeBorderColorSameAsPositive: true,
        axisPosition: "automatic",
        border: false,
        gradient: true,
        direction: "context",
        minLength: 10,
        maxLength: 90,
      };
    } else if (
      token.name.localName === "dataBar"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.localName === "cfRule"
      && parent.namespaceUri === X14_NAMESPACE
      && currentRule
    ) {
      if (currentRule.dataBarSeen) invalidFile("An x14 conditional-format rule has duplicate data bars.");
      const minLength = parseUnsignedInteger(attribute(token, "minLength"), "An x14 data-bar minimum length") ?? 10;
      const maxLength = parseUnsignedInteger(attribute(token, "maxLength"), "An x14 data-bar maximum length") ?? 90;
      if (minLength > maxLength || maxLength > 100) {
        invalidFile("An x14 data-bar length is outside the supported range.");
      }
      const direction = attribute(token, "direction") ?? "context";
      if (!new Set(["context", "leftToRight", "rightToLeft"]).has(direction)) {
        invalidFile("An x14 data-bar direction is invalid.");
      }
      const axisPosition = attribute(token, "axisPosition") ?? "automatic";
      if (!new Set(["automatic", "middle", "none"]).has(axisPosition)) {
        invalidFile("An x14 data-bar axis position is invalid.");
      }
      Object.assign(currentRule, {
        dataBarSeen: true,
        showValue: parseBoolean(attribute(token, "showValue"), true),
        negativeColorSameAsPositive: parseBoolean(
          attribute(token, "negativeBarColorSameAsPositive"),
          false,
        ),
        negativeBorderColorSameAsPositive: parseBoolean(
          attribute(token, "negativeBarBorderColorSameAsPositive"),
          true,
        ),
        axisPosition,
        border: parseBoolean(attribute(token, "border"), false),
        gradient: parseBoolean(attribute(token, "gradient"), true),
        direction,
        minLength,
        maxLength,
      });
    } else if (
      token.name.localName === "cfvo"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.localName === "dataBar"
      && parent.namespaceUri === X14_NAMESPACE
      && currentRule
    ) {
      if (currentValue) invalidFile("x14 data-bar value objects must not be nested.");
      currentValue = { type: attribute(token, "type") };
      currentRule.values.push(currentValue);
    } else if (
      token.name.localName === "f"
      && token.name.namespaceUri === XM_NAMESPACE
      && parent?.localName === "cfvo"
      && parent.namespaceUri === X14_NAMESPACE
      && currentValue
    ) {
      if (capture) invalidFile("An x14 data-bar formula is nested incorrectly.");
      capture = "formula";
      captureText = "";
    } else if (
      token.name.namespaceUri === X14_NAMESPACE
      && parent?.localName === "dataBar"
      && parent.namespaceUri === X14_NAMESPACE
      && currentRule
      && new Set([
        "fillColor",
        "borderColor",
        "negativeFillColor",
        "negativeBorderColor",
        "axisColor",
      ]).has(token.name.localName)
    ) {
      const property = token.name.localName === "negativeFillColor"
        ? "negativeColor"
        : token.name.localName;
      if (currentRule[property as keyof MutableX14DataBarRule] !== undefined) {
        invalidFile(`An x14 data bar contains a duplicate ${token.name.localName}.`);
      }
      Object.assign(currentRule, { [property]: parseColor(token) });
    } else if (
      token.name.localName === "sqref"
      && token.name.namespaceUri === XM_NAMESPACE
      && parent?.localName === "conditionalFormatting"
      && parent.namespaceUri === X14_NAMESPACE
      && currentGroup
    ) {
      if (capture || currentGroup.ranges) {
        invalidFile("An x14 conditional-format range is duplicated or nested incorrectly.");
      }
      capture = "sqref";
      captureText = "";
    }
    stack.push({
      localName: token.name.localName,
      namespaceUri: token.name.namespaceUri,
      ...(extensionUri ? { extensionUri } : {}),
    });
  }
  if (!rootSeen) invalidFile("The worksheet part is empty.");
  return result;
}

export function parseSpreadsheetMlConditionalFormats(
  bytes: Uint8Array,
  differentialStyleCount: number,
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
  theme?: SpreadsheetMlTheme,
): XlsxCoreConditionalFormatRuleRecord[] {
  const extensions = parseX14DataBarExtensions(bytes, warnings, sheetName);
  const matchedExtensionIds = new Set<string>();
  const result: XlsxCoreConditionalFormatRuleRecord[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let ranges: XlsxCoreMergeRecord[] | null = null;
  let currentRule: MutableConditionalRule | null = null;
  let formulaText: string | null = null;
  let extensionIdText: string | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (formulaText !== null) formulaText += token.value;
      if (extensionIdText !== null) extensionIdText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "formula") && formulaText !== null && currentRule) {
        currentRule.formulas.push(readXstringText(ended, formulaText));
        formulaText = null;
      } else if (
        ended?.localName === "id"
        && ended.namespaceUri === X14_NAMESPACE
        && extensionIdText !== null
        && currentRule
      ) {
        if (currentRule.extensionId) {
          invalidFile("A conditional-format rule contains duplicate x14 extension ids.");
        }
        currentRule.extensionId = parseGuid(
          extensionIdText,
          "A conditional-format x14 extension id",
        );
        extensionIdText = null;
      } else if (isParent(ended, "cfRule") && currentRule && ranges) {
        if (currentRule.priority === undefined) {
          invalidFile("A conditional-format rule is missing its priority.");
        }
        if (
          currentRule.differentialStyleIndex !== undefined
          && currentRule.differentialStyleIndex >= differentialStyleCount
        ) {
          invalidFile("A conditional-format rule references a missing differential style.");
        }
        if (currentRule.hasIconSet && currentRule.type !== "iconSet") {
          warnings.add(
            "conditional-formats",
            "An icon-set extension on a conditional-format rule is not imported.",
            sheetName,
          );
        }
        if (currentRule.hasUnsupportedExtension && currentRule.type !== "dataBar") {
          warnings.add(
            "conditional-formats",
            "Conditional-format extension metadata is not preserved.",
            sheetName,
          );
        }
        let extension: X14DataBarExtension | undefined;
        if (currentRule.extensionId) {
          if (currentRule.type !== "dataBar") {
            warnings.add(
              "conditional-formats",
              "An x14 data-bar link on a non-data-bar rule was ignored.",
              sheetName,
            );
          } else {
            extension = extensions.get(currentRule.extensionId);
            if (!extension) {
              warnings.add(
                "conditional-formats",
                "A linked x14 data-bar extension is missing; the standard fallback was imported.",
                sheetName,
              );
            } else {
              if (matchedExtensionIds.has(currentRule.extensionId)) {
                invalidFile("Multiple conditional-format rules reference the same x14 GUID.");
              }
              if (!rangesEqual(ranges, extension.ranges)) {
                invalidFile("A linked x14 data-bar extension targets a different range.");
              }
              matchedExtensionIds.add(currentRule.extensionId);
            }
          }
        }
        const condition = buildCondition(currentRule, theme, warnings, sheetName, extension);
        if (condition) {
          result.push({
            ranges: ranges.map((range) => ({
              start: { ...range.start },
              end: { ...range.end },
            })),
            priority: currentRule.priority,
            stopIfTrue: currentRule.stopIfTrue,
            ...(currentRule.differentialStyleIndex !== undefined
              ? { differentialStyleIndex: currentRule.differentialStyleIndex }
              : {}),
            condition,
          });
        }
        currentRule = null;
      } else if (isParent(ended, "conditionalFormatting")) {
        ranges = null;
      }
      continue;
    }
    if (token.type !== "start-element") continue;
    const parent = stack[stack.length - 1];
    if (stack.length === 0) {
      if (
        rootSeen
        || token.name.localName !== "worksheet"
        || !isSpreadsheetMlNamespace(token.name.namespaceUri)
      ) {
        invalidFile("The worksheet part has an invalid root element.");
      }
      rootSeen = true;
    } else if (isSpreadsheetMlNamespace(token.name.namespaceUri)) {
      if (
        token.name.localName === "conditionalFormatting"
        && isParent(parent, "worksheet")
      ) {
        if (ranges) invalidFile("Conditional-format groups must not be nested.");
        ranges = parseRanges(attribute(token, "sqref"));
        if (parseBoolean(attribute(token, "pivot"), false)) {
          warnings.add(
            "conditional-formats",
            "Pivot-scoped conditional formats are imported as ordinary range rules.",
            sheetName,
          );
        }
      } else if (token.name.localName === "cfRule" && isParent(parent, "conditionalFormatting")) {
        if (!ranges || currentRule) invalidFile("Conditional-format rules must be direct group children.");
        currentRule = createMutableRule(token);
      } else if (currentRule && token.name.localName === "formula" && isParent(parent, "cfRule")) {
        formulaText = "";
      } else if (currentRule && token.name.localName === "cfvo") {
        const value = {
          type: attribute(token, "type"),
          value: attribute(token, "val"),
          inclusive: parseBoolean(attribute(token, "gte"), true),
        };
        if (isParent(parent, "colorScale")) currentRule.colorScaleValues.push(value);
        else if (isParent(parent, "dataBar")) currentRule.dataBarValues.push(value);
        else if (isParent(parent, "iconSet")) currentRule.iconSetValues.push(value);
      } else if (currentRule && token.name.localName === "color") {
        if (isParent(parent, "colorScale")) currentRule.colorScaleColors.push(parseColor(token));
        else if (isParent(parent, "dataBar")) currentRule.dataBarColors.push(parseColor(token));
      } else if (currentRule && token.name.localName === "dataBar" && isParent(parent, "cfRule")) {
        currentRule.dataBarShowValue = parseBoolean(attribute(token, "showValue"), true);
        const minLength = parseUnsignedInteger(attribute(token, "minLength"), "A data-bar minimum length");
        const maxLength = parseUnsignedInteger(attribute(token, "maxLength"), "A data-bar maximum length");
        currentRule.dataBarHasUnsupportedOptions =
          (minLength !== undefined && minLength !== 10)
          || (maxLength !== undefined && maxLength !== 90);
      } else if (currentRule && token.name.localName === "iconSet" && isParent(parent, "cfRule")) {
        currentRule.hasIconSet = true;
        currentRule.iconSetType = attribute(token, "iconSet") ?? "3TrafficLights1";
        currentRule.iconSetShowValue = parseBoolean(attribute(token, "showValue"), true);
        currentRule.iconSetReverse = parseBoolean(attribute(token, "reverse"), false);
        currentRule.iconSetHasCustomIcons = parseBoolean(attribute(token, "custom"), false);
      } else if (currentRule && token.name.localName === "cf" && isParent(parent, "iconSet")) {
        currentRule.iconSetHasCustomIcons = true;
      } else if (
        currentRule
        && token.name.localName === "ext"
        && isParent(parent, "extLst")
      ) {
        if (attribute(token, "uri") !== X14_CONDITIONAL_FORMAT_RULE_ID_EXTENSION_URI) {
          currentRule.hasUnsupportedExtension = true;
        }
      }
    } else if (
      currentRule
      && token.name.localName === "id"
      && token.name.namespaceUri === X14_NAMESPACE
      && parent?.extensionUri === X14_CONDITIONAL_FORMAT_RULE_ID_EXTENSION_URI
    ) {
      if (extensionIdText !== null || currentRule.extensionId) {
        invalidFile("A conditional-format rule contains duplicate x14 extension ids.");
      }
      extensionIdText = "";
    }
    const extensionUri = (
      isSpreadsheetMlNamespace(token.name.namespaceUri)
      && token.name.localName === "ext"
    ) ? attribute(token, "uri") : undefined;
    stack.push({
      localName: token.name.localName,
      namespaceUri: token.name.namespaceUri,
      ...(extensionUri ? { extensionUri } : {}),
    });
  }
  if (!rootSeen) invalidFile("The worksheet part is empty.");
  for (const id of extensions.keys()) {
    if (matchedExtensionIds.has(id)) continue;
    warnings.add(
      "conditional-formats",
      "An unlinked x14 data-bar extension was ignored.",
      sheetName,
    );
  }
  return result;
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
  namespaceUri = SPREADSHEETML_NAMESPACE,
  prefix: string | null = null,
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri, ...(prefix ? { prefix } : {}) },
    ...(attributes.length > 0 ? { attributes } : {}),
    ...(children.length > 0 ? { children } : {}),
  };
}

function plainAttribute(localName: string, value: string): XmlWriteAttribute {
  return { name: { localName }, value };
}

function colorElement(color: string): XmlElementNode {
  const match = color.trim().match(/^#?([0-9a-f]{6})$/i);
  if (!match) invalidFile(`A conditional-format color is invalid: ${JSON.stringify(color)}.`);
  return element("color", [plainAttribute("rgb", `FF${match[1]!.toUpperCase()}`)]);
}

function x14ColorElement(localName: string, color: string): XmlElementNode {
  const match = color.trim().match(/^#?([0-9a-f]{6})$/i);
  if (!match) invalidFile(`A conditional-format color is invalid: ${JSON.stringify(color)}.`);
  return element(
    localName,
    [plainAttribute("rgb", `FF${match[1]!.toUpperCase()}`)],
    [],
    X14_NAMESPACE,
    "x14",
  );
}

function textNode(value: string): XmlWriteNode {
  return { type: "text", value };
}

function cellReference(row: number, col: number): string {
  if (
    !Number.isInteger(row)
    || !Number.isInteger(col)
    || row < 0
    || col < 0
    || row >= MAX_XLSX_ROWS
    || col >= MAX_XLSX_COLUMNS
  ) {
    return invalidFile("A conditional-format range contains an invalid cell coordinate.");
  }
  return `${colToLetter(col)}${row + 1}`;
}

function rangeReference(range: XlsxCoreMergeRecord): string {
  const start = cellReference(range.start.row, range.start.col);
  const end = cellReference(range.end.row, range.end.col);
  if (range.end.row < range.start.row || range.end.col < range.start.col) {
    return invalidFile("A conditional-format range is reversed.");
  }
  return start === end ? start : `${start}:${end}`;
}

function formulaElement(expression: string): XmlElementNode {
  if (!expression.trim()) invalidFile("A conditional-format formula is empty.");
  return element("formula", [], [{
    type: "text",
    value: serializeSpreadsheetFormula(expression.replace(/^=/, "")),
  }]);
}

function operandText(operand: XlsxCoreConditionalFormatOperand): string {
  if (typeof operand === "number") {
    if (!Number.isFinite(operand)) {
      invalidFile("A conditional-format operand must be finite.");
    }
    return String(operand);
  }
  return operand.expression;
}

function stopElement(stop: XlsxCoreConditionalFormatStop): XmlElementNode {
  switch (stop.type) {
    case "min":
    case "max":
      return element("cfvo", [plainAttribute("type", stop.type)]);
    case "mid":
      return element("cfvo", [
        plainAttribute("type", "percentile"),
        plainAttribute("val", "50"),
      ]);
    case "number":
      if (!Number.isFinite(stop.value)) {
        invalidFile("A conditional-format number stop must be finite.");
      }
      return element("cfvo", [
        plainAttribute("type", "num"),
        plainAttribute("val", String(stop.value)),
      ]);
    case "percent":
    case "percentile":
      if (!Number.isFinite(stop.value) || stop.value < 0 || stop.value > 100) {
        invalidFile("Conditional-format percent and percentile stops must be between 0 and 100.");
      }
      return element("cfvo", [
        plainAttribute("type", stop.type),
        plainAttribute("val", String(stop.value)),
      ]);
    case "formula":
      if (!stop.expression.trim()) invalidFile("A conditional-format formula stop is empty.");
      return element("cfvo", [
        plainAttribute("type", "formula"),
        plainAttribute("val", serializeSpreadsheetFormula(stop.expression.replace(/^=/, ""))),
      ]);
  }
}

function iconSetThresholdElement(
  threshold: XlsxCoreConditionalFormatIconSetThreshold,
): XmlElementNode {
  const attributes: XmlWriteAttribute[] = [];
  switch (threshold.type) {
    case "number":
      attributes.push(
        plainAttribute("type", "num"),
        plainAttribute("val", conditionalValueObjectOperandText(threshold.value)),
      );
      break;
    case "percent":
    case "percentile":
      if (
        typeof threshold.value === "number"
        && (threshold.value < 0 || threshold.value > 100)
      ) {
        invalidFile("Icon-set percent and percentile thresholds must be between 0 and 100.");
      }
      attributes.push(
        plainAttribute("type", threshold.type),
        plainAttribute("val", conditionalValueObjectOperandText(threshold.value)),
      );
      break;
    case "formula":
      if (!threshold.expression.trim()) invalidFile("An icon-set formula threshold is empty.");
      attributes.push(
        plainAttribute("type", "formula"),
        plainAttribute("val", serializeSpreadsheetFormula(threshold.expression.replace(/^=/, ""))),
      );
      break;
  }
  if (!threshold.inclusive) attributes.push(plainAttribute("gte", "0"));
  return element("cfvo", attributes);
}

function conditionalValueObjectOperandText(
  operand: XlsxCoreConditionalFormatOperand,
): string {
  if (typeof operand === "number") {
    if (!Number.isFinite(operand)) {
      invalidFile("A conditional-format value-object operand must be finite.");
    }
    return String(operand);
  }
  if (!operand.expression.trim()) {
    return invalidFile("A conditional-format value-object formula is empty.");
  }
  return serializeSpreadsheetFormula(operand.expression.replace(/^=/, ""));
}

function x14StopElement(
  stop: Exclude<XlsxCoreConditionalFormatStop, { readonly type: "mid" }>,
  position: "min" | "max",
): XmlElementNode {
  let type: string;
  let formula: string | undefined;
  switch (stop.type) {
    case "min":
      if (position !== "min") invalidFile("An x14 data-bar maximum cannot use a minimum stop.");
      type = "autoMin";
      break;
    case "max":
      if (position !== "max") invalidFile("An x14 data-bar minimum cannot use a maximum stop.");
      type = "autoMax";
      break;
    case "number":
      if (!Number.isFinite(stop.value)) {
        invalidFile("A conditional-format number stop must be finite.");
      }
      type = "num";
      formula = String(stop.value);
      break;
    case "percent":
    case "percentile":
      if (!Number.isFinite(stop.value) || stop.value < 0 || stop.value > 100) {
        invalidFile("Conditional-format percent and percentile stops must be between 0 and 100.");
      }
      type = stop.type;
      formula = String(stop.value);
      break;
    case "formula":
      if (!stop.expression.trim()) invalidFile("A conditional-format formula stop is empty.");
      type = "formula";
      formula = serializeSpreadsheetFormula(stop.expression.replace(/^=/, ""));
      break;
  }
  return element("cfvo", [plainAttribute("type", type)], [
    ...(formula === undefined
      ? []
      : [element("f", [], [textNode(formula)], XM_NAMESPACE, "xm")]),
  ], X14_NAMESPACE, "x14");
}

function conditionalFormatExtensionId(index: number): string {
  const suffix = (index + 1).toString(16).toUpperCase().padStart(12, "0");
  if (suffix.length > 12) invalidFile("A worksheet contains too many conditional-format rules.");
  return `{00000000-0000-4000-8000-${suffix}}`;
}

function standardDataBarExtensionId(id: string): XmlElementNode {
  return element("extLst", [], [
    element("ext", [
      plainAttribute("uri", X14_CONDITIONAL_FORMAT_RULE_ID_EXTENSION_URI),
    ], [
      element("id", [], [textNode(id)], X14_NAMESPACE, "x14"),
    ]),
  ]);
}

function x14DataBarConditionalFormatting(
  rule: XlsxCoreConditionalFormatRuleRecord & {
    readonly condition: Extract<XlsxCoreConditionalFormatCondition, { readonly type: "dataBar" }>;
  },
  id: string,
): XmlElementNode {
  const { condition } = rule;
  if (!condition.negativeColor || !condition.axisColor) {
    invalidFile("x14 data-bar negative and axis colors must be defined together.");
  }
  return element("conditionalFormatting", [], [
    element("cfRule", [
      plainAttribute("type", "dataBar"),
      plainAttribute("id", id),
    ], [
      element("dataBar", [
        plainAttribute("minLength", "0"),
        plainAttribute("maxLength", "100"),
        plainAttribute("showValue", condition.showValue ? "1" : "0"),
        plainAttribute("border", "0"),
        plainAttribute("gradient", "0"),
        plainAttribute("direction", "context"),
        plainAttribute("negativeBarColorSameAsPositive", "0"),
        plainAttribute("negativeBarBorderColorSameAsPositive", "1"),
        plainAttribute("axisPosition", "automatic"),
      ], [
        x14StopElement(condition.min, "min"),
        x14StopElement(condition.max, "max"),
        x14ColorElement("negativeFillColor", condition.negativeColor),
        x14ColorElement("axisColor", condition.axisColor),
      ], X14_NAMESPACE, "x14"),
    ], X14_NAMESPACE, "x14"),
    element(
      "sqref",
      [],
      [textNode(rule.ranges.map(rangeReference).join(" "))],
      XM_NAMESPACE,
      "xm",
    ),
  ], X14_NAMESPACE, "x14");
}

const WRITE_CELL_OPERATORS: Readonly<Record<
  Extract<XlsxCoreConditionalFormatCondition, { readonly type: "cellValue" }>["operator"],
  string
>> = {
  equalTo: "equal",
  notEqualTo: "notEqual",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterThanOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessThanOrEqual",
  between: "between",
  notBetween: "notBetween",
};

function quoteFormulaText(value: string): string {
  return `"${value.replace(/"/g, '""')}"`;
}

function formulaTextOperand(value: XlsxCoreConditionalFormatFormulaOperand): string {
  if (!value.expression.trim()) invalidFile("A conditional-format text formula is empty.");
  return `(${value.expression.replace(/^=/, "")})`;
}

function textExpressionFormula(
  operator: Extract<XlsxCoreConditionalFormatCondition, { readonly type: "text" }>["operator"],
  operand: string,
  anchor: string,
): string {
  switch (operator) {
    case "contains":
      return `NOT(ISERROR(SEARCH(${operand},${anchor})))`;
    case "notContains":
      return `ISERROR(SEARCH(${operand},${anchor}))`;
    case "beginsWith":
      return `LEFT(${anchor},LEN(${operand}))=${operand}`;
    case "endsWith":
      return `RIGHT(${anchor},LEN(${operand}))=${operand}`;
    case "equalTo":
      return `LOWER(${anchor})=LOWER(${operand})`;
  }
}

const DATE_COMPARISON_OPERATORS: Readonly<Record<
  Extract<XlsxCoreConditionalFormatCondition, { readonly type: "date" }>["operator"],
  string
>> = {
  dateIs: "=",
  dateBefore: "<",
  dateOnOrBefore: "<=",
  dateAfter: ">",
  dateOnOrAfter: ">=",
};

function conditionNodes(
  condition: XlsxCoreConditionalFormatCondition,
  anchor: string,
): { attributes: XmlWriteAttribute[]; children: XmlWriteNode[] } {
  switch (condition.type) {
    case "cellValue":
      return {
        attributes: [
          plainAttribute("type", "cellIs"),
          plainAttribute("operator", WRITE_CELL_OPERATORS[condition.operator]),
        ],
        children: [
          formulaElement(operandText(condition.value)),
          ...(condition.operator === "between" || condition.operator === "notBetween"
            ? [formulaElement(operandText(condition.value2))]
            : []),
        ],
      };
    case "formula":
      return {
        attributes: [plainAttribute("type", "expression")],
        children: [formulaElement(condition.expression)],
      };
    case "text": {
      if (typeof condition.value !== "string") {
        return {
          attributes: [plainAttribute("type", "expression")],
          children: [formulaElement(textExpressionFormula(
            condition.operator,
            formulaTextOperand(condition.value),
            anchor,
          ))],
        };
      }
      if (condition.operator === "equalTo") {
        return {
          attributes: [
            plainAttribute("type", "cellIs"),
            plainAttribute("operator", "equal"),
          ],
          children: [formulaElement(quoteFormulaText(condition.value))],
        };
      }
      const text = quoteFormulaText(condition.value);
      const formula = condition.operator === "contains"
        ? `NOT(ISERROR(SEARCH(${text},${anchor})))`
        : condition.operator === "notContains"
          ? `ISERROR(SEARCH(${text},${anchor}))`
          : condition.operator === "beginsWith"
            ? `LEFT(${anchor},LEN(${text}))=${text}`
            : `RIGHT(${anchor},LEN(${text}))=${text}`;
      const type = condition.operator === "contains"
        ? "containsText"
        : condition.operator === "notContains" ? "notContainsText" : condition.operator;
      const operator = condition.operator === "contains" ? "containsText" : type;
      return {
        attributes: [
          plainAttribute("type", type),
          plainAttribute("operator", operator),
          plainAttribute("text", condition.value),
        ],
        children: [formulaElement(formula)],
      };
    }
    case "blank": {
      const blank = condition.operator === "blank";
      return {
        attributes: [plainAttribute("type", blank ? "containsBlanks" : "notContainsBlanks")],
        children: [formulaElement(`LEN(TRIM(${anchor}))${blank ? "=0" : ">0"}`)],
      };
    }
    case "error": {
      const error = condition.operator === "error";
      return {
        attributes: [plainAttribute("type", error ? "containsErrors" : "notContainsErrors")],
        children: [formulaElement(error ? `ISERROR(${anchor})` : `NOT(ISERROR(${anchor}))`)],
      };
    }
    case "duplicateValues":
      return {
        attributes: [plainAttribute("type", condition.operator === "duplicate" ? "duplicateValues" : "uniqueValues")],
        children: [],
      };
    case "rankedValues":
      if (
        !Number.isInteger(condition.value)
        || condition.value < 1
        || (condition.mode === "percent" && condition.value > 100)
      ) {
        invalidFile("A ranked-values conditional-format rule has an invalid rank.");
      }
      return {
        attributes: [
          plainAttribute("type", "top10"),
          plainAttribute("rank", String(condition.value)),
          ...(condition.direction === "bottom" ? [plainAttribute("bottom", "1")] : []),
          ...(condition.mode === "percent" ? [plainAttribute("percent", "1")] : []),
        ],
        children: [],
      };
    case "averageValues": {
      const above = condition.operator === "aboveAverage" || condition.operator === "atOrAboveAverage";
      const equal = condition.operator === "atOrAboveAverage" || condition.operator === "atOrBelowAverage";
      return {
        attributes: [
          plainAttribute("type", "aboveAverage"),
          plainAttribute("aboveAverage", above ? "1" : "0"),
          ...(equal ? [plainAttribute("equalAverage", "1")] : []),
        ],
        children: [],
      };
    }
    case "relativeDate":
      return {
        attributes: [
          plainAttribute("type", "timePeriod"),
          plainAttribute("timePeriod", condition.operator),
        ],
        children: [],
      };
    case "date": {
      const operand = typeof condition.value === "number"
        ? operandText(condition.value)
        : `(${operandText(condition.value)})`;
      return {
        attributes: [plainAttribute("type", "expression")],
        children: [formulaElement(
          `INT(${anchor})${DATE_COMPARISON_OPERATORS[condition.operator]}INT(${operand})`,
        )],
      };
    }
    case "colorScale": {
      const hasMid = condition.midColor !== undefined;
      if (hasMid !== (condition.mid !== undefined)) {
        invalidFile("A three-color scale must define both its middle stop and color.");
      }
      return {
        attributes: [plainAttribute("type", "colorScale")],
        children: [element("colorScale", [], [
          stopElement(condition.min),
          ...(hasMid ? [stopElement(condition.mid!)] : []),
          stopElement(condition.max),
          colorElement(condition.minColor),
          ...(hasMid ? [colorElement(condition.midColor!)] : []),
          colorElement(condition.maxColor),
        ])],
      };
    }
    case "dataBar":
      return {
        attributes: [plainAttribute("type", "dataBar")],
        children: [element("dataBar", [
          plainAttribute("showValue", condition.showValue ? "1" : "0"),
        ], [
          stopElement(condition.min),
          stopElement(condition.max),
          colorElement(condition.color),
        ])],
      };
    case "iconSet":
      if (!SUPPORTED_ICON_SET_IDS.has(condition.iconSet)) {
        invalidFile(`The icon set ${JSON.stringify(condition.iconSet)} is not supported.`);
      }
      return {
        attributes: [plainAttribute("type", "iconSet")],
        children: [element("iconSet", [
          plainAttribute("iconSet", condition.iconSet),
          plainAttribute("showValue", condition.showValue ? "1" : "0"),
          ...(condition.reverse ? [plainAttribute("reverse", "1")] : []),
        ], [
          element("cfvo", [plainAttribute("type", "percent"), plainAttribute("val", "0")]),
          iconSetThresholdElement(condition.thresholds[0]),
          iconSetThresholdElement(condition.thresholds[1]),
        ])],
      };
  }
}

export interface WrittenSpreadsheetMlConditionalFormats {
  readonly standard: readonly XmlElementNode[];
  readonly extension?: XmlElementNode;
}

export function writeSpreadsheetMlConditionalFormats(
  rules: readonly XlsxCoreConditionalFormatRuleRecord[],
  differentialStyleCount: number,
): WrittenSpreadsheetMlConditionalFormats {
  const x14Rules: XmlElementNode[] = [];
  const standard = rules.map((rule, index) => {
    if (!Number.isInteger(rule.priority) || rule.priority < 1) {
      invalidFile("A conditional-format priority must be a positive integer.");
    }
    if (rule.ranges.length === 0) invalidFile("A conditional-format rule has no ranges.");
    if (
      rule.differentialStyleIndex !== undefined
      && (
        !Number.isInteger(rule.differentialStyleIndex)
        || rule.differentialStyleIndex < 0
        || rule.differentialStyleIndex >= differentialStyleCount
      )
    ) {
      invalidFile("A conditional-format rule references a missing differential style.");
    }
    const ranges = rule.ranges.map(rangeReference);
    const anchor = cellReference(rule.ranges[0]!.start.row, rule.ranges[0]!.start.col);
    const condition = conditionNodes(rule.condition, anchor);
    const hasNegativeColor = rule.condition.type === "dataBar"
      && rule.condition.negativeColor !== undefined;
    const hasAxisColor = rule.condition.type === "dataBar"
      && rule.condition.axisColor !== undefined;
    if (hasNegativeColor !== hasAxisColor) {
      invalidFile("x14 data-bar negative and axis colors must be defined together.");
    }
    const extensionId = hasNegativeColor && rule.condition.type === "dataBar"
      ? conditionalFormatExtensionId(index)
      : undefined;
    if (extensionId && rule.condition.type === "dataBar") {
      x14Rules.push(x14DataBarConditionalFormatting({
        ...rule,
        condition: rule.condition,
      }, extensionId));
    }
    return element("conditionalFormatting", [
      plainAttribute("sqref", ranges.join(" ")),
    ], [element("cfRule", [
      ...condition.attributes,
      ...(rule.differentialStyleIndex !== undefined
        ? [plainAttribute("dxfId", String(rule.differentialStyleIndex))]
        : []),
      plainAttribute("priority", String(rule.priority)),
      ...(rule.stopIfTrue ? [plainAttribute("stopIfTrue", "1")] : []),
    ], [
      ...condition.children,
      ...(extensionId ? [standardDataBarExtensionId(extensionId)] : []),
    ])]);
  });
  const extension = x14Rules.length > 0
    ? element("extLst", [], [
        element("ext", [
          plainAttribute("uri", X14_CONDITIONAL_FORMATS_EXTENSION_URI),
        ], [
          element(
            "conditionalFormattings",
            [],
            x14Rules,
            X14_NAMESPACE,
            "x14",
          ),
        ]),
      ])
    : undefined;
  return {
    standard,
    ...(extension ? { extension } : {}),
  };
}
