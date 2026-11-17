import {validationFormulaBasis} from "@msheet/workbook-runtime";
import { cellKey, colToLetter, labelToCoord, letterToCol, spansWholeAxis } from "@msheet/core/cell-address";
import { isValidNamedRangeName, resolveNamedRange } from "@msheet/core/named-ranges";
import type {
  DataValidationComparisonOperator,
  DataValidationListSource,
  DataValidationNumericMode,
  DataValidationOperand,
  DataValidationRule,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import { translateFormulaReferences } from "@msheet/formula-language";
import {normalizeDataValidationRules} from "@msheet/data-validation";
import type {XlsxBridgeDocument} from "./xlsx-bridge-document";
import {
  XlsxWorkbookFormatError,
  type XlsxCoreDataValidationRecord,
  type XlsxCoreDataValidationType,
} from "@msheet/xlsx";
import {
  MAX_XLSX_COLUMNS,
  MAX_XLSX_DATA_VALIDATION_ERROR_LENGTH,
  MAX_XLSX_DATA_VALIDATION_LITERAL_LIST_LENGTH,
  MAX_XLSX_DATA_VALIDATION_PROMPT_LENGTH,
  MAX_XLSX_DATA_VALIDATION_TITLE_LENGTH,
  MAX_XLSX_ROWS,
  WarningBag,
  xlsxRuleFormulaAnchor,
  quoteExcelSheetName,
} from "./xlsx-codec-shared";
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


export function parseDataValidationRangeSource(
  expression: string,
  currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>,
): {kind: "range"; sheetId: string; range: {start: {row: number; col: number}; end: {row: number; col: number}}} | null {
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


/** Axis syntax belongs only to validation lists: hyperlinks and INDIRECT's
 * single-cell argument keep the shared cell-range parser above. */
function parseDataValidationListRangeSource(expression: string, currentSheetId: string,
  sheets: Readonly<Record<string, Worksheet>>): ReturnType<typeof parseDataValidationRangeSource> {
  const cellRange = parseDataValidationRangeSource(expression, currentSheetId, sheets);
  if (cellRange) return cellRange;
  const normalized = expression.trim().replace(/^=/, ""), separator = normalized.lastIndexOf("!");
  const sheetId = separator < 0 ? currentSheetId
    : findStateSheetIdByName(sheets, unquoteExcelSheetName(normalized.slice(0, separator)));
  if (!sheetId) return null;
  const refs = (separator < 0 ? normalized : normalized.slice(separator + 1)).replace(/\$/g, "").split(":");
  if (refs.length !== 2) return null;
  let range;
  if (refs.every(ref => /^[A-Z]{1,3}$/i.test(ref))) {
    const first = letterToCol(refs[0].toUpperCase()), last = letterToCol(refs[1].toUpperCase());
    range = {start: {row: 0, col: Math.min(first, last)},
      end: {row: MAX_XLSX_ROWS - 1, col: Math.max(first, last)}};
  } else if (refs.every(ref => /^[1-9]\d*$/.test(ref))) {
    const first = Number(refs[0]) - 1, last = Number(refs[1]) - 1;
    range = {start: {row: Math.min(first, last), col: 0}, end: {row: Math.max(first, last), col: MAX_XLSX_COLUMNS - 1}};
  } else return null;
  if (range.end.row < range.start.row || range.end.col < range.start.col
    || range.end.row >= MAX_XLSX_ROWS || range.end.col >= MAX_XLSX_COLUMNS) return null;
  return {kind: "range", sheetId, range};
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
  const range = parseDataValidationListRangeSource(formula, currentSheetId, sheets);
  if (range) {
    const {start, end} = range.range;
    const reference = spansWholeAxis(range.range, "col") ? `$${start.row + 1}:$${end.row + 1}`
      : spansWholeAxis(range.range, "row") ? `$${colToLetter(start.col)}:$${colToLetter(end.col)}` : absoluteSelectionRangeReference(range.range);
    const qualified = formula.includes("!") ? `${quoteExcelSheetName(sheets[range.sheetId].name)}!` : "";
    return {kind: "reference", formula: `=${qualified}${reference}`};
  }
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


export function coreDataValidationsToState(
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
    const anchor = xlsxRuleFormulaAnchor(ranges);
    if (!anchor) continue;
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
          ...(source.kind === "reference" ? {formulaAnchor: {...anchor}} : {}),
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
        formulaAnchor: { ...anchor },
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
      };
      const basis = validationFormulaBasis(condition);
      if (basis.needsImplicitAnchor) condition = basis.rebuild(undefined, {...anchor}) as typeof condition;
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


export function absoluteSelectionRangeReference(range: {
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


function stateDataValidationOperandToCore(
  operand: DataValidationOperand,
  slots: ReturnType<typeof validationFormulaBasis>["slots"],
  slotId: "operand" | "operand2",
  formulaAnchor: { row: number; col: number } | undefined,
  targetAnchor: { row: number; col: number },
  warnings: WarningBag, sheetName: string,
): string {
  if (operand.kind === "literal") return String(operand.value);
  const anchor = formulaAnchor ?? targetAnchor;
  const slot = slots.find(candidate => candidate.id === slotId);
  if (!slot) throw new TypeError("Missing validation formula slot.");
  return rebaseValidationFormula(slot.formula, anchor, targetAnchor, warnings, sheetName);
}


function rebaseValidationFormula(formula: string, anchor: {row: number; col: number}, target: {row: number; col: number},
  warnings: WarningBag, sheetName: string) {
  const translated = translateFormulaReferences(formula, target.row - anchor.row, target.col - anchor.col);
  const restored = translateFormulaReferences(translated, anchor.row - target.row, anchor.col - target.col);
  if (restored.toUpperCase() !== formula.toUpperCase()) warnings.add("data-validation",
    "Data-validation formulas lose references when rebased to the XLSX bounding-box anchor; caller-specific results may change. Save as .msheet to preserve these references.", sheetName);
  return translated.replace(/^=/, "");
}


function dataValidationFormulaRequiresX14(formula: string | undefined): boolean {
  return formula?.includes("!") === true;
}


function stateDataValidationListToCore(
  source: DataValidationListSource,
  state: XlsxBridgeDocument,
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
  if (source.formula.endsWith("#REF!")) {
    warnings.add("data-validation", "A validation source deleted by structural edits was not exported.", sheetName);
    return null;
  }
  const separator = source.formula.lastIndexOf("!");
  if (separator >= 0 && !findStateSheetIdByName(state.sheets, unquoteExcelSheetName(source.formula.slice(1, separator)))) {
    warnings.add("data-validation", "A validation source worksheet is missing.", sheetName);
    return null;
  }
  return {formula: source.formula.slice(1), dialect: dataValidationFormulaRequiresX14(source.formula) ? "x14" : "standard"};
}


export function stateDataValidationsToCore(
  sheet: Worksheet,
  state: XlsxBridgeDocument,
  warnings: WarningBag,
): XlsxCoreDataValidationRecord[] {
  const normalized = normalizeDataValidationRules(sheet.dataValidationRules) ?? [];
  const result: XlsxCoreDataValidationRecord[] = [];
  for (const rule of normalized) {
    const anchor = xlsxRuleFormulaAnchor(rule.ranges);
    if (!anchor) continue;
    let type: XlsxCoreDataValidationType;
    let formula1: string;
    let formula2: string | undefined;
    let operator: DataValidationComparisonOperator | undefined;
    let dialect: "standard" | "x14" = "standard";
    let showDropDown = false;
    const condition = rule.condition, basis = validationFormulaBasis(condition);
    if (condition.kind === "list") {
      const list = stateDataValidationListToCore(
        condition.source,
        state,
        warnings,
        sheet.name,
      );
      if (!list) continue;
      type = "list";
      formula1 = condition.source.kind === "reference"
        ? rebaseValidationFormula(condition.source.formula, basis.anchor!, anchor, warnings, sheet.name) : list.formula;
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
      formula1 = rebaseValidationFormula(basis.slots[0].formula, basis.anchor!, anchor, warnings, sheet.name);
      dialect = dataValidationFormulaRequiresX14(formula1) ? "x14" : "standard";
    } else {
      type = STATE_DATA_VALIDATION_TYPES[condition.mode];
      operator = condition.operator;
      formula1 = stateDataValidationOperandToCore(
        condition.operand,
        basis.slots,
        "operand",
        basis.anchor,
        anchor,
        warnings, sheet.name,
      );
      formula2 = condition.operand2
        ? stateDataValidationOperandToCore(
            condition.operand2,
            basis.slots,
            "operand2",
            basis.anchor,
            anchor,
            warnings, sheet.name,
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
