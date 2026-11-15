import type { CellData, CellFormat } from "@msheet/core/types";
import { cloneCellFormat, mergeCellFormats } from "@msheet/core/cell-format";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend, parseNumericInputDetailsWithSeparators, type NumericBackend } from "@msheet/core/numeric";
import { parseTemporalInput, type DateOrderPreference, type TemporalInputShape } from "@msheet/core/temporal";
import {parseDisplayFormat} from "@msheet/formula/display-format-parser";
import { buildInferredPercentDisplayFormat, isRegionalDateDisplayFormat } from "@msheet/formula/display-format";
import { resolveBooleanLiteral } from "@msheet/formula/localization";
import { canonicalizeFormulaInput, getFormulaExpression, normalizeFormulaInput } from "./input";
import { refreshCommittedCellInput } from "./cell-source";
import type { FormulaFunctionRegistryReadView } from "./function-registry";

/** Excel text input needs @ with no numeric placeholder or date/time token in any section. */
export function isTextInputDisplayFormat(pattern: string | undefined): boolean {
  if (pattern === undefined) return false;
  const tokens = parseDisplayFormat(pattern).sections.flatMap(section => section.parts);
  return tokens.some(token => token.kind === "text")
    && !tokens.some(token => token.kind === "date" || token.kind === "duration" || token.kind === "number" && /[0#?]/.test(token.raw));
}

const DATE_AUTO_FORMATS = new Set(["m/d/yy", "d-mmm-yy", "d-mmm", "mmm-yy", "m/d/yy h:mm"]);
// Excel-probed time family; mm:ss remains inferred. Custom mmss.0 is kept.
const TIME_AUTO_FORMATS = new Set(["h:mm", "h:mm AM/PM", "h:mm:ss", "h:mm:ss AM/PM", "mm:ss", "[h]:mm:ss", "mm:ss.0"]);
const PERCENT_AUTO_FORMATS = new Set(["0%", "0.00%"]);
// # ??/?? is inferred, unprobed. Matching is exact except regional built-ins 14/22.
const OTHER_AUTO_FORMATS = new Set(["0.00E+00", "# ?/?", "# ??/??"]);

/** Entry sees the authored cell/axis base supplied by its owning path, never CF.
 * All formats are sticky for input with no automatic format (including formulas).
 */
function applyAutoDisplayFormat(cell: CellData, shape: TemporalInputShape | {kind: "percent"; fractionDigits: number}): void {
  const current = cell.format?.displayFormat;
  const dateFamily = isRegionalDateDisplayFormat(current) || DATE_AUTO_FORMATS.has(current ?? "");
  const timeFamily = TIME_AUTO_FORMATS.has(current ?? "");
  const percentFamily = PERCENT_AUTO_FORMATS.has(current ?? "");
  // Every other code is kept, including #,##0.00 (inferred, unprobed).
  if (current && current !== "General" && !dateFamily && !timeFamily && !percentFamily && !OTHER_AUTO_FORMATS.has(current)) return;
  if (shape.kind === "general") {
    cell.format = mergeCellFormats(cell.format, {displayFormat: undefined});
    return;
  }
  if (shape.kind === "percent" ? percentFamily : shape.kind === "time" ? timeFamily : dateFamily) return;
  const displayFormat = shape.kind === "percent" ? buildInferredPercentDisplayFormat(shape.fractionDigits)
    : shape.kind === "date-numeric" ? "m/d/yy"
    : shape.kind === "date-month-year" ? "mmm-yy"
    : shape.kind === "date-month-name" ? "d-mmm-yy"
    : shape.kind === "date-time" ? "m/d/yy h:mm"
    : shape.fraction ? "mm:ss.0"
    : shape.duration ? "[h]:mm:ss"
    : `h:mm${shape.seconds ? ":ss" : ""}${shape.ampm ? " AM/PM" : ""}`;
  cell.format = mergeCellFormats(cell.format, {displayFormat});
}

export interface CellInputDataOptions {
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  format?: CellFormat;
  formulaMode?: "user" | "canonical";
  functionLanguage?: string;
  functionRegistry?: FormulaFunctionRegistryReadView;
  locale?: string;
  numericBackend?: NumericBackend;
  /** Reparse an unchanged editor recommit without inferring a new number format. */
  preserveDisplayFormat?: boolean;
  thousandsSeparator?: string;
}

/**
 * Creates detached cell data using the workbook input semantics without
 * mutating a document. This is safe to run in a preparation worker.
 */
export function createCellDataFromInput(
  input: string,
  options: CellInputDataOptions = {},
): CellData {
  const cell: CellData = {
    input,
    value: null,
  };
  const format = options.format && Object.keys(options.format).length === 0 ? {} : cloneCellFormat(options.format);
  if (format) cell.format = format;
  parseInput(
    cell,
    options.numericBackend ?? numberBackend,
    options.locale,
    options.dateOrderPreference,
    options.decimalSeparator,
    options.thousandsSeparator,
    options.functionLanguage,
    options.formulaMode,
    options.functionRegistry,
    options.preserveDisplayFormat,
  );
  return cell;
}

/**
 * Parse a cell's input and set its value and formula.
 * Does NOT trigger recalculation of dependents.
 */
export function parseInput(
  cell: CellData,
  numeric: NumericBackend = numberBackend,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
  formulaMode: "user" | "canonical" = "user",
  functionRegistry?: FormulaFunctionRegistryReadView,
  preserveDisplayFormat = false,
): void {
  if (cell.input !== "" && isTextInputDisplayFormat(cell.format?.displayFormat)) {
    cell.value = cell.input.startsWith("'") ? cell.input.slice(1) : cell.input;
    cell.source = {kind: "text"};
    return;
  }
  cell.input = normalizeFormulaInput(cell.input);
  const input = cell.input.trim();

  if (cell.input === "") {
    cell.value = null;
    cell.source = undefined;
    return;
  }

  const formulaExpression = getFormulaExpression(input);
  if (formulaExpression !== null) {
    cell.input = formulaMode === "canonical"
      ? canonicalizeFormulaInput(cell.input, {
          decimalSeparator: ".",
          functionRegistry,
        })
      : canonicalizeFormulaInput(cell.input, {
          locale,
          functionLanguage,
          decimalSeparator,
          functionRegistry,
        });
    cell.value = null;
    cell.source = { kind: "formula" };
    return;
  }

  // Excel accepts only exact, unquoted classic error names as typed literals.
  // Match the untrimmed input so surrounding spaces continue to force text.
  const errorLiteral = /^#(?:N\/A|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!)$/i.exec(cell.input);
  // `$` can match before a final line break; require the entire input too.
  if (errorLiteral?.[0] === cell.input) {
    cell.input = cell.input.toUpperCase();
    cell.value = new SpreadsheetError(cell.input as ErrorType);
    cell.source = undefined;
    return;
  }

  const firstChar = input[0] ?? "";
  const couldBeNumeric = (
    (firstChar >= "0" && firstChar <= "9")
    || firstChar === "+"
    || firstChar === "-"
    || firstChar === "."
    || firstChar === ","
    || (decimalSeparator !== "" && firstChar === decimalSeparator)
  );

  // Numeric parsing uses whole-string regular expressions. Most spreadsheet
  // text cannot be numeric based on its first character, so avoid sending long
  // prose through that path.
  const numericInput = couldBeNumeric
    ? parseNumericInputDetailsWithSeparators(input, {
        locale,
        decimalSeparator,
        thousandsSeparator,
      })
    : null;
  if (numericInput !== null && input !== "") {
    cell.value = numericInput.value;
    cell.source = {
      kind: "number",
      fractionDigits: numericInput.fractionDigits,
      isPercent: numericInput.isPercent,
    };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    if (!preserveDisplayFormat && numericInput.isPercent) applyAutoDisplayFormat(cell, {kind: "percent", fractionDigits: numericInput.fractionDigits});
    return;
  }

  // All supported date/time syntaxes are short and contain a digit, including
  // month-name dates. This keeps long text cells away from temporal regexes.
  const couldBeTemporal = input.length <= 64 && /\d/.test(input);
  const temporal = couldBeTemporal
    ? parseTemporalInput(input, locale, dateOrderPreference, {grammar: "input", decimalSeparator})
    : null;
  if (temporal !== null) {
    if (!preserveDisplayFormat && temporal.shape) applyAutoDisplayFormat(cell, temporal.shape);
    cell.value = numeric.fromNumber(temporal.serialNumber);
    cell.source = temporal.shape?.kind === "general"
      ? {kind: "number", fractionDigits: 0, isPercent: false}
      : {kind: "temporal", temporalKind: temporal.kind};
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    return;
  }

  // Try to parse as boolean
  const booleanValue = resolveBooleanLiteral(input);
  if (booleanValue !== null) {
    cell.value = booleanValue;
    cell.source = { kind: "boolean" };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    return;
  }

  // Otherwise it's a string
  cell.value = cell.input;
  cell.source = { kind: "text" };
}

