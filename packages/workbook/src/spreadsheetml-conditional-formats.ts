import { colToLetter, labelToCoord } from "@msheet/core/cell-address";
import {
  tokenizeXml,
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
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;

export interface SpreadsheetMlConditionalFormatWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableConditionalValueObject {
  type?: string;
  value?: string;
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
  hasExtension: boolean;
  hasUnsupportedAverageOptions: boolean;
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
  return token.attributes.find((candidate) => (
    candidate.name.localName === localName && candidate.name.namespaceUri === null
  ))?.value;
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
  const [startText, endText = startText, extra] = reference.split(":");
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
      if (rule.dataBarHasUnsupportedOptions || rule.hasExtension) {
        warnings.add(
          "conditional-formats",
          "Advanced data-bar lengths, axes, gradients, and negative colors are not preserved.",
          sheetName,
        );
      }
      const min = parseStop(rule.dataBarValues[0], "min");
      const max = parseStop(rule.dataBarValues[1], "max");
      if (min.type === "mid" || max.type === "mid") {
        invalidFile("A data-bar conditional format cannot use a middle stop.");
      }
      return {
        type: "dataBar",
        color: resolveRuleColor(rule.dataBarColors[0], theme, warnings, sheetName),
        min,
        max,
        showValue: rule.dataBarShowValue,
      };
    }
    case "iconSet":
      warnings.add(
        "conditional-formats",
        "Icon-set conditional formats are not imported yet.",
        sheetName,
      );
      return null;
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
    hasExtension: false,
    hasUnsupportedAverageOptions: (
      parseUnsignedInteger(
        attribute(token, "stdDev"),
        "A conditional-format standard-deviation threshold",
      ) ?? 0
    ) !== 0,
  };
}

export function parseSpreadsheetMlConditionalFormats(
  bytes: Uint8Array,
  differentialStyleCount: number,
  warnings: SpreadsheetMlConditionalFormatWarningSink,
  sheetName: string,
  theme?: SpreadsheetMlTheme,
): XlsxCoreConditionalFormatRuleRecord[] {
  const result: XlsxCoreConditionalFormatRuleRecord[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let ranges: XlsxCoreMergeRecord[] | null = null;
  let currentRule: MutableConditionalRule | null = null;
  let formulaText: string | null = null;

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (formulaText !== null) formulaText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (isParent(ended, "formula") && formulaText !== null && currentRule) {
        currentRule.formulas.push(formulaText);
        formulaText = null;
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
        if (currentRule.hasExtension && currentRule.type !== "dataBar") {
          warnings.add(
            "conditional-formats",
            "Conditional-format extension metadata is not preserved.",
            sheetName,
          );
        }
        const condition = buildCondition(currentRule, theme, warnings, sheetName);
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
        const value = { type: attribute(token, "type"), value: attribute(token, "val") };
        if (isParent(parent, "colorScale")) currentRule.colorScaleValues.push(value);
        else if (isParent(parent, "dataBar")) currentRule.dataBarValues.push(value);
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
      } else if (currentRule && token.name.localName === "extLst") {
        currentRule.hasExtension = true;
      }
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }
  if (!rootSeen) invalidFile("The worksheet part is empty.");
  return result;
}

function element(
  localName: string,
  attributes: readonly XmlWriteAttribute[] = [],
  children: readonly XmlWriteNode[] = [],
): XmlElementNode {
  return {
    type: "element",
    name: { localName, namespaceUri: SPREADSHEETML_NAMESPACE },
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
  }
}

export function writeSpreadsheetMlConditionalFormats(
  rules: readonly XlsxCoreConditionalFormatRuleRecord[],
  differentialStyleCount: number,
): XmlElementNode[] {
  return rules.map((rule) => {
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
    return element("conditionalFormatting", [
      plainAttribute("sqref", ranges.join(" ")),
    ], [element("cfRule", [
      ...condition.attributes,
      ...(rule.differentialStyleIndex !== undefined
        ? [plainAttribute("dxfId", String(rule.differentialStyleIndex))]
        : []),
      plainAttribute("priority", String(rule.priority)),
      ...(rule.stopIfTrue ? [plainAttribute("stopIfTrue", "1")] : []),
    ], condition.children)]);
  });
}
