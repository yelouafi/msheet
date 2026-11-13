import type { CellData, CellFormat } from "@msheet/core/types";
import { cloneCellFormat, mergeCellFormats } from "@msheet/core/cell-format";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { numberBackend, parseNumericInputDetailsWithSeparators, type NumericBackend } from "@msheet/core/numeric";
import { parseTemporalInput, type DateOrderPreference } from "@msheet/core/temporal";
import {parseDisplayFormat} from "@msheet/formula/display-format-parser";
import { buildInferredPercentDisplayFormat } from "@msheet/formula/display-format";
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

function applyAutoDisplayFormat(
  cell: CellData,
  displayFormat?: string,
): void {
  const hasAutoDisplayFormat = cell.format?.displayFormatSource === "auto";

  // Excel infers a percent format only for General, retaining existing precision.
  if (displayFormat) {
    if (!cell.format?.displayFormat || cell.format.displayFormat === "General") {
      cell.format = mergeCellFormats(cell.format, {
        displayFormat,
        displayFormatSource: "auto",
      });
    }
    return;
  }

  if (hasAutoDisplayFormat) {
    cell.format = mergeCellFormats(cell.format, {
      displayFormat: undefined,
      displayFormatSource: undefined,
    });
  }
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
    applyAutoDisplayFormat(cell);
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
    applyAutoDisplayFormat(cell);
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
    applyAutoDisplayFormat(cell);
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
    applyAutoDisplayFormat(
      cell,
      numericInput.isPercent
        ? buildInferredPercentDisplayFormat(numericInput.fractionDigits)
        : undefined,
    );
    return;
  }

  // All supported date/time syntaxes are short and contain a digit, including
  // month-name dates. This keeps long text cells away from temporal regexes.
  const couldBeTemporal = input.length <= 64 && /\d/.test(input);
  const temporal = couldBeTemporal
    ? parseTemporalInput(input, locale, dateOrderPreference)
    : null;
  if (temporal !== null) {
    cell.value = numeric.fromNumber(temporal.serialNumber);
    cell.source = {
      kind: "temporal",
      temporalKind: temporal.kind,
    };
    refreshCommittedCellInput(
      cell,
      locale,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
    );
    applyAutoDisplayFormat(cell);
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
    applyAutoDisplayFormat(cell);
    return;
  }

  // Otherwise it's a string
  cell.value = cell.input;
  cell.source = { kind: "text" };
  applyAutoDisplayFormat(cell);
}

