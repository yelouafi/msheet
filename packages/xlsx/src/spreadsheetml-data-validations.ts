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
  XlsxCoreDataValidationErrorStyle,
  XlsxCoreDataValidationOperator,
  XlsxCoreDataValidationRecord,
  XlsxCoreDataValidationType,
  XlsxCoreMergeRecord,
} from "./xlsx-core-records";
import {
  normalizeSpreadsheetFormula,
  serializeSpreadsheetFormula,
} from "./spreadsheetml-formulas";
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
const X14_DATA_VALIDATIONS_EXTENSION_URI =
  "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}";
const MAX_XLSX_ROWS = 1_048_576;
const MAX_XLSX_COLUMNS = 16_384;
const MAX_DATA_VALIDATIONS = 65_534;
const MAX_FORMULA_LENGTH = 8_192;

export interface SpreadsheetMlDataValidationWarningSink {
  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void;
}

interface ElementFrame {
  localName: string;
  namespaceUri: string | null;
}

interface MutableDataValidation {
  dialect: "standard" | "x14";
  ranges?: XlsxCoreMergeRecord[];
  type?: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank: boolean;
  showDropDown: boolean;
  showInputMessage: boolean;
  showErrorMessage: boolean;
  errorStyle?: string;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  error?: string;
}

interface CollectionState {
  dialect: "standard" | "x14";
  declaredCount?: number;
  actualCount: number;
}

function invalidFile(message: string): never {
  throw new XlsxWorkbookFormatError("invalid-file", message);
}

function isSpreadsheetMlNamespace(namespaceUri: string | null): boolean {
  return namespaceUri === SPREADSHEETML_NAMESPACE
    || namespaceUri === STRICT_SPREADSHEETML_NAMESPACE;
}

function isFrame(
  frame: ElementFrame | undefined,
  localName: string,
  namespaceUri: string,
): boolean {
  return frame?.localName === localName && frame.namespaceUri === namespaceUri;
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

function parseUnsignedInteger(value: string | undefined, label: string): number | undefined {
  if (value === undefined) return undefined;
  if (!/^[0-9]+$/.test(value)) invalidFile(`${label} must be an unsigned integer.`);
  const parsed = Number(value);
  if (!Number.isSafeInteger(parsed)) invalidFile(`${label} is outside the supported range.`);
  return parsed;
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
    return invalidFile(`A data-validation range is invalid: ${JSON.stringify(reference)}.`);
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
    return invalidFile(`A data-validation range is invalid: ${JSON.stringify(reference)}.`);
  }
  return { start, end };
}

function parseRanges(value: string | undefined): XlsxCoreMergeRecord[] {
  const references = value?.trim().split(/\s+/).filter(Boolean) ?? [];
  if (references.length === 0) invalidFile("A data-validation rule has no sqref ranges.");
  return references.map(parseRange);
}

const TYPES = new Set<XlsxCoreDataValidationType>([
  "whole", "decimal", "list", "date", "time", "textLength", "custom",
]);
const OPERATORS = new Set<XlsxCoreDataValidationOperator>([
  "between", "notBetween", "equal", "notEqual", "lessThan", "lessThanOrEqual",
  "greaterThan", "greaterThanOrEqual",
]);
const ERROR_STYLES = new Set<XlsxCoreDataValidationErrorStyle>([
  "stop", "warning", "information",
]);

function finishRule(
  source: MutableDataValidation,
  warnings: SpreadsheetMlDataValidationWarningSink,
  sheetName: string,
): XlsxCoreDataValidationRecord | null {
  if (!source.ranges?.length) invalidFile("A data-validation rule has no sqref ranges.");
  if (source.type === undefined || source.type === "none") {
    warnings.add("data-validation", "A no-op data-validation rule was not imported.", sheetName);
    return null;
  }
  if (!TYPES.has(source.type as XlsxCoreDataValidationType)) {
    warnings.add("data-validation", "An unsupported data-validation type was not imported.", sheetName);
    return null;
  }
  const type = source.type as XlsxCoreDataValidationType;
  const numeric = type === "whole"
    || type === "decimal"
    || type === "date"
    || type === "time"
    || type === "textLength";
  const operatorText = source.operator ?? "between";
  const operator = OPERATORS.has(operatorText as XlsxCoreDataValidationOperator)
    ? operatorText as XlsxCoreDataValidationOperator
    : invalidFile("A data-validation rule has an invalid comparison operator.");
  const formula1 = source.formula1?.trim();
  const formula2 = source.formula2?.trim();
  if (
    (formula1?.length ?? 0) > MAX_FORMULA_LENGTH
    || (formula2?.length ?? 0) > MAX_FORMULA_LENGTH
  ) {
    invalidFile("A data-validation formula exceeds the XLSX formula limit.");
  }
  if ((numeric || type === "list" || type === "custom") && !formula1) {
    invalidFile("A data-validation rule is missing formula1.");
  }
  const needsFormula2 = numeric && (operator === "between" || operator === "notBetween");
  if (needsFormula2 && !formula2) {
    invalidFile("A between data-validation rule is missing formula2.");
  }
  if (!needsFormula2 && formula2) {
    warnings.add(
      "data-validation",
      "An unused data-validation formula2 value was not imported.",
      sheetName,
    );
  }
  const errorStyleText = source.errorStyle ?? "stop";
  if (!ERROR_STYLES.has(errorStyleText as XlsxCoreDataValidationErrorStyle)) {
    invalidFile("A data-validation rule has an invalid error style.");
  }
  return {
    ranges: source.ranges,
    dialect: source.dialect,
    type,
    ...(numeric ? { operator } : {}),
    ...(formula1 ? { formula1: normalizeSpreadsheetFormula(formula1) } : {}),
    ...(needsFormula2 && formula2
      ? { formula2: normalizeSpreadsheetFormula(formula2) }
      : {}),
    allowBlank: source.allowBlank,
    showDropDown: source.showDropDown,
    showInputMessage: source.showInputMessage,
    showErrorMessage: source.showErrorMessage,
    errorStyle: errorStyleText as XlsxCoreDataValidationErrorStyle,
    ...(source.promptTitle !== undefined ? { promptTitle: source.promptTitle } : {}),
    ...(source.prompt !== undefined ? { prompt: source.prompt } : {}),
    ...(source.errorTitle !== undefined ? { errorTitle: source.errorTitle } : {}),
    ...(source.error !== undefined ? { error: source.error } : {}),
  };
}

function createMutableRule(
  token: XmlStartElementToken,
  dialect: "standard" | "x14",
  warnings: SpreadsheetMlDataValidationWarningSink,
  sheetName: string,
): MutableDataValidation {
  const imeMode = attribute(token, "imeMode");
  if (imeMode && imeMode !== "noControl") {
    warnings.add("data-validation", "Data-validation IME modes are not preserved.", sheetName);
  }
  return {
    dialect,
    ...(dialect === "standard" ? { ranges: parseRanges(attribute(token, "sqref")) } : {}),
    type: attribute(token, "type"),
    operator: attribute(token, "operator"),
    allowBlank: parseBoolean(attribute(token, "allowBlank"), false),
    showDropDown: parseBoolean(attribute(token, "showDropDown"), false),
    showInputMessage: parseBoolean(attribute(token, "showInputMessage"), false),
    showErrorMessage: parseBoolean(attribute(token, "showErrorMessage"), false),
    errorStyle: attribute(token, "errorStyle"),
    promptTitle: attribute(token, "promptTitle"),
    prompt: attribute(token, "prompt"),
    errorTitle: attribute(token, "errorTitle"),
    error: attribute(token, "error"),
  };
}

function semanticKey(record: XlsxCoreDataValidationRecord): string {
  const { dialect: _dialect, ...semantic } = record;
  return JSON.stringify(semantic);
}

export function parseSpreadsheetMlDataValidations(
  bytes: Uint8Array,
  warnings: SpreadsheetMlDataValidationWarningSink,
  sheetName: string,
): XlsxCoreDataValidationRecord[] {
  const parsed: XlsxCoreDataValidationRecord[] = [];
  const stack: ElementFrame[] = [];
  let rootSeen = false;
  let standardCollectionSeen = false;
  let x14CollectionSeen = false;
  let collection: CollectionState | null = null;
  let currentRule: MutableDataValidation | null = null;
  let capture: "formula1" | "formula2" | "sqref" | null = null;
  let captureText = "";

  for (const token of tokenizeXml(bytes)) {
    if (token.type === "text" || token.type === "cdata") {
      if (capture) captureText += token.value;
      continue;
    }
    if (token.type === "end-element") {
      const ended = stack.pop();
      if (capture && ended?.localName === "f" && ended.namespaceUri === XM_NAMESPACE) captureText = readXstringText(ended, captureText);
      if (capture && ended?.localName === capture) {
        if (!currentRule) invalidFile("A data-validation value appears outside a rule.");
        if (capture === "sqref") currentRule.ranges = parseRanges(captureText);
        else currentRule[capture] = readXstringText(ended, captureText);
        capture = null;
        captureText = "";
      } else if (
        currentRule
        && ended?.localName === "dataValidation"
        && (
          isSpreadsheetMlNamespace(ended.namespaceUri)
          || ended.namespaceUri === X14_NAMESPACE
        )
      ) {
        if (!collection || collection.dialect !== currentRule.dialect) {
          invalidFile("A data-validation rule is outside its collection.");
        }
        collection.actualCount += 1;
        if (collection.actualCount > MAX_DATA_VALIDATIONS) {
          throw new XlsxWorkbookFormatError(
            "file-too-large",
            "A worksheet contains too many data-validation rules.",
          );
        }
        const record = finishRule(currentRule, warnings, sheetName);
        if (record) parsed.push(record);
        currentRule = null;
      } else if (
        collection
        && ended?.localName === "dataValidations"
        && (
          isSpreadsheetMlNamespace(ended.namespaceUri)
          || ended.namespaceUri === X14_NAMESPACE
        )
      ) {
        if (
          collection.declaredCount !== undefined
          && collection.declaredCount !== collection.actualCount
        ) {
          invalidFile("A data-validations count does not match its child rules.");
        }
        collection = null;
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
    } else if (
      token.name.localName === "dataValidations"
      && isSpreadsheetMlNamespace(token.name.namespaceUri)
      && isFrame(parent, "worksheet", parent?.namespaceUri ?? "")
    ) {
      if (standardCollectionSeen || collection) {
        invalidFile("A worksheet contains duplicate standard data-validations collections.");
      }
      standardCollectionSeen = true;
      collection = {
        dialect: "standard",
        declaredCount: parseUnsignedInteger(attribute(token, "count"), "The data-validations count"),
        actualCount: 0,
      };
      if (
        parseBoolean(attribute(token, "disablePrompts"), false)
        || attribute(token, "xWindow") !== undefined
        || attribute(token, "yWindow") !== undefined
      ) {
        warnings.add("data-validation", "Data-validation prompt-window placement is not preserved.", sheetName);
      }
    } else if (
      token.name.localName === "dataValidations"
      && token.name.namespaceUri === X14_NAMESPACE
    ) {
      if (x14CollectionSeen || collection) {
        invalidFile("A worksheet contains duplicate x14 data-validations collections.");
      }
      x14CollectionSeen = true;
      collection = {
        dialect: "x14",
        declaredCount: parseUnsignedInteger(attribute(token, "count"), "The x14 data-validations count"),
        actualCount: 0,
      };
      if (
        parseBoolean(attribute(token, "disablePrompts"), false)
        || attribute(token, "xWindow") !== undefined
        || attribute(token, "yWindow") !== undefined
      ) {
        warnings.add("data-validation", "Data-validation prompt-window placement is not preserved.", sheetName);
      }
    } else if (
      token.name.localName === "dataValidation"
      && collection
      && (
        (collection.dialect === "standard" && isSpreadsheetMlNamespace(token.name.namespaceUri))
        || (collection.dialect === "x14" && token.name.namespaceUri === X14_NAMESPACE)
      )
    ) {
      if (currentRule) invalidFile("Data-validation rules must not be nested.");
      currentRule = createMutableRule(token, collection.dialect, warnings, sheetName);
    } else if (
      currentRule
      && (token.name.localName === "formula1" || token.name.localName === "formula2")
      && (
        isSpreadsheetMlNamespace(token.name.namespaceUri)
        || token.name.namespaceUri === X14_NAMESPACE
      )
    ) {
      if (capture) invalidFile("Data-validation formula elements must not be nested.");
      capture = token.name.localName;
      captureText = "";
    } else if (
      currentRule?.dialect === "x14"
      && token.name.localName === "sqref"
      && token.name.namespaceUri === XM_NAMESPACE
    ) {
      if (capture) invalidFile("A data-validation sqref element is nested incorrectly.");
      capture = "sqref";
      captureText = "";
    }
    stack.push({ localName: token.name.localName, namespaceUri: token.name.namespaceUri });
  }

  if (!rootSeen) invalidFile("The worksheet part is empty.");
  if (parsed.length > MAX_DATA_VALIDATIONS) {
    throw new XlsxWorkbookFormatError(
      "file-too-large",
      "A worksheet contains too many data-validation rules.",
    );
  }
  const result = new Map<string, XlsxCoreDataValidationRecord>();
  for (const record of parsed) {
    const key = semanticKey(record);
    const existing = result.get(key);
    if (!existing || record.dialect === "x14") result.set(key, record);
  }
  return [...result.values()];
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
    return invalidFile("A data-validation range contains an invalid cell coordinate.");
  }
  return `${colToLetter(col)}${row + 1}`;
}

function rangeReference(range: XlsxCoreMergeRecord): string {
  const start = cellReference(range.start.row, range.start.col);
  const end = cellReference(range.end.row, range.end.col);
  if (range.end.row < range.start.row || range.end.col < range.start.col) {
    return invalidFile("A data-validation range is reversed.");
  }
  return start === end ? start : `${start}:${end}`;
}

function formulaText(value: string): string {
  const normalized = value.replace(/^=/, "").trim();
  if (!normalized) invalidFile("A data-validation formula is empty.");
  if (normalized.length > MAX_FORMULA_LENGTH) {
    invalidFile("A data-validation formula exceeds the XLSX formula limit.");
  }
  return serializeSpreadsheetFormula(normalized);
}

function ruleAttributes(record: XlsxCoreDataValidationRecord): XmlWriteAttribute[] {
  if (!TYPES.has(record.type)) invalidFile("A core data-validation type is invalid.");
  const numeric = record.type === "whole"
    || record.type === "decimal"
    || record.type === "date"
    || record.type === "time"
    || record.type === "textLength";
  if (numeric && (!record.operator || !OPERATORS.has(record.operator))) {
    invalidFile("A numeric data-validation rule has an invalid operator.");
  }
  if (!ERROR_STYLES.has(record.errorStyle)) {
    invalidFile("A data-validation rule has an invalid error style.");
  }
  return [
    plainAttribute("type", record.type),
    ...(numeric ? [plainAttribute("operator", record.operator!)] : []),
    plainAttribute("allowBlank", record.allowBlank ? "1" : "0"),
    ...(record.showDropDown ? [plainAttribute("showDropDown", "1")] : []),
    plainAttribute("showInputMessage", record.showInputMessage ? "1" : "0"),
    plainAttribute("showErrorMessage", record.showErrorMessage ? "1" : "0"),
    ...(record.errorStyle !== "stop"
      ? [plainAttribute("errorStyle", record.errorStyle)]
      : []),
    ...(record.promptTitle !== undefined
      ? [plainAttribute("promptTitle", record.promptTitle)]
      : []),
    ...(record.prompt !== undefined ? [plainAttribute("prompt", record.prompt)] : []),
    ...(record.errorTitle !== undefined
      ? [plainAttribute("errorTitle", record.errorTitle)]
      : []),
    ...(record.error !== undefined ? [plainAttribute("error", record.error)] : []),
  ];
}

function validateFormulaShape(record: XlsxCoreDataValidationRecord): void {
  if (record.ranges.length === 0) invalidFile("A data-validation rule has no ranges.");
  const numeric = record.type === "whole"
    || record.type === "decimal"
    || record.type === "date"
    || record.type === "time"
    || record.type === "textLength";
  if ((numeric || record.type === "list" || record.type === "custom") && !record.formula1) {
    invalidFile("A data-validation rule is missing formula1.");
  }
  const needsFormula2 = numeric
    && (record.operator === "between" || record.operator === "notBetween");
  if (needsFormula2 !== !!record.formula2) {
    invalidFile(needsFormula2
      ? "A between data-validation rule is missing formula2."
      : "A data-validation rule contains an unexpected formula2.");
  }
}

function standardRule(record: XlsxCoreDataValidationRecord): XmlElementNode {
  validateFormulaShape(record);
  return element("dataValidation", [
    ...ruleAttributes(record),
    plainAttribute("sqref", record.ranges.map(rangeReference).join(" ")),
  ], [
    ...(record.formula1
      ? [element("formula1", [], [textNode(formulaText(record.formula1))])]
      : []),
    ...(record.formula2
      ? [element("formula2", [], [textNode(formulaText(record.formula2))])]
      : []),
  ]);
}

function x14Formula(localName: "formula1" | "formula2", value: string): XmlElementNode {
  return element(localName, [], [
    element("f", [], [textNode(formulaText(value))], XM_NAMESPACE, "xm"),
  ], X14_NAMESPACE, "x14");
}

function x14Rule(record: XlsxCoreDataValidationRecord): XmlElementNode {
  validateFormulaShape(record);
  return element("dataValidation", ruleAttributes(record), [
    ...(record.formula1 ? [x14Formula("formula1", record.formula1)] : []),
    ...(record.formula2 ? [x14Formula("formula2", record.formula2)] : []),
    element(
      "sqref",
      [],
      [textNode(record.ranges.map(rangeReference).join(" "))],
      XM_NAMESPACE,
      "xm",
    ),
  ], X14_NAMESPACE, "x14");
}

export interface WrittenSpreadsheetMlDataValidations {
  readonly standard?: XmlElementNode;
  readonly extension?: XmlElementNode;
}

export function writeSpreadsheetMlDataValidations(
  records: readonly XlsxCoreDataValidationRecord[],
): WrittenSpreadsheetMlDataValidations {
  if (records.length > MAX_DATA_VALIDATIONS) {
    invalidFile("A worksheet contains too many data-validation rules.");
  }
  const standardRecords = records.filter((record) => record.dialect === "standard");
  const x14Records = records.filter((record) => record.dialect === "x14");
  const standard = standardRecords.length > 0
    ? element("dataValidations", [
        plainAttribute("count", String(standardRecords.length)),
      ], standardRecords.map(standardRule))
    : undefined;
  const extension = x14Records.length > 0
    ? element("extLst", [], [
        element("ext", [
          plainAttribute("uri", X14_DATA_VALIDATIONS_EXTENSION_URI),
        ], [
          element("dataValidations", [
            plainAttribute("count", String(x14Records.length)),
          ], x14Records.map(x14Rule), X14_NAMESPACE, "x14"),
        ]),
      ])
    : undefined;
  return {
    ...(standard ? { standard } : {}),
    ...(extension ? { extension } : {}),
  };
}
