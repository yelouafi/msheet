import type {EvaluationClock} from "@msheet/core/temporal";
import {resolveCurrencySymbol} from "@msheet/core/locale-settings";
import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { NumericBackend, NumericValue } from "@msheet/core/numeric";
import { resolveNumericSeparators, isNumericValue } from "@msheet/core/numeric";
import {parseTemporalInput, resolveTemporalLocale, type DateOrder, type DateOrderPreference} from "@msheet/core/temporal";
import {
  getArrayLikeScalarValue,
  getArrayLikeTopLeftValue,
  isArrayLikeValue,
  type FormulaResult,
} from "./reference-value";

export interface ResolvedValueConversion {
  readonly numeric: NumericBackend;
  readonly decimalSeparator: string;
  readonly thousandsSeparator: string;
  readonly dateOrder: DateOrder;
  readonly locale: string;
  readonly currencySymbol: string;
}

export interface ValueConversionContext {
  readonly conversion: ResolvedValueConversion;
  readonly clock: EvaluationClock;
}

/** Hosts construct one immutable conversion for a settings snapshot, never per cell. */
export function resolveValueConversion(settings: {
  locale: string; decimalSeparator?: string; thousandsSeparator?: string;
  dateOrderPreference?: DateOrderPreference; currencySymbol?: string;
}, numeric: NumericBackend): ResolvedValueConversion {
  const separators = resolveNumericSeparators(settings);
  return Object.freeze({numeric, ...separators, locale: settings.locale,
    dateOrder: !settings.dateOrderPreference || settings.dateOrderPreference === "browser"
      ? resolveTemporalLocale(settings.locale).dateOrder : settings.dateOrderPreference,
    currencySymbol: resolveCurrencySymbol(settings.locale, settings.currencySymbol)});
}

const numberGrammar = new WeakMap<ResolvedValueConversion, RegExp>();
function escapePattern(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Formula-only numeric grammar; core typed-input defaults deliberately stay separate. */
function parseFormulaNumber(text: string, ctx: ValueConversionContext): NumericValue | null {
  const conversion = ctx.conversion;
  let grammar = numberGrammar.get(conversion);
  if (!grammar) {
    const decimal = escapePattern(conversion.decimalSeparator);
    const grouping = escapePattern(conversion.thousandsSeparator);
    const integer = grouping ? `(?:[0-9]+(?:${grouping}[0-9]{3,})*)` : "[0-9]+";
    grammar = new RegExp(`^[+-]?(?:${integer}(?:${decimal}[0-9]*)?|${decimal}[0-9]+)(?:[eE][+-]?[0-9]+)?$`);
    numberGrammar.set(conversion, grammar);
  }
  if (!grammar.test(text)) return null;
  const normalized = (conversion.thousandsSeparator
    ? text.split(conversion.thousandsSeparator).join("") : text)
    .replace(conversion.decimalSeparator, ".");
  return conversion.numeric.parseText(normalized);
}

/** One formula value grammar. Criteria operands intentionally accept only workbook currency. */
export function parseFormulaValueText(
  text: string, ctx: ValueConversionContext, currency: "value" | "criterion" = "value",
): NumericValue | null {
  // Every accepted form contains an ASCII digit. Ordinary prose never reaches other parsers.
  if (!/[0-9]/.test(text)) return null;
  const trimmed = text.trim();
  const plain = parseFormulaNumber(trimmed, ctx);
  if (plain) return plain;
  // A leading word can only be workbook currency or temporal text. Let core
  // recognize the latter directly, without decoration work or a second number parse.
  if (/^[A-Za-z]/.test(trimmed) && !trimmed.startsWith(ctx.conversion.currencySymbol)) {
    const temporal = parseFormulaTemporalText(trimmed, ctx);
    return temporal ? ctx.conversion.numeric.fromNumber(temporal.serialNumber) : null;
  }
  let body = trimmed;
  let negative = false;
  let signed = false;
  function stripSignOrParentheses(): void {
    if (body.startsWith("(") && body.endsWith(")") && !signed) {
      negative = true; signed = true; body = body.slice(1, -1).trim();
    } else if (/^[+-]/.test(body) && !signed) {
      negative = body[0] === "-"; signed = true; body = body.slice(1).trim();
    }
  }
  stripSignOrParentheses();
  const {currencySymbol, decimalSeparator, thousandsSeparator, numeric} = ctx.conversion;
  const symbols = currency === "criterion" ? [currencySymbol] : [currencySymbol, "€"];
  for (const symbol of symbols) {
    // Settings may contain arbitrary display text; it must not eat numeric syntax.
    if (!symbol || /[0-9]/.test(symbol) || symbol.includes(decimalSeparator)
      || (thousandsSeparator && symbol.includes(thousandsSeparator))) continue;
    if (body.startsWith(symbol)) {
      body = body.slice(symbol.length).trim(); stripSignOrParentheses(); break;
    }
    if (symbol === "€" && body.endsWith(symbol)) {
      body = body.slice(0, -symbol.length).trim(); break;
    }
  }
  let percent = false;
  if (body.startsWith("%")) {percent = true; body = body.slice(1).trim();}
  else if (body.endsWith("%")) {percent = true; body = body.slice(0, -1).trim();}
  // A sign must have been consumed exactly once, outside the numeric grammar.
  const parsed = /^[+-]/.test(body) ? null : parseFormulaNumber(body, ctx);
  if (parsed) return numeric.fromNumber(numeric.toApproxNumber(parsed) * (negative ? -1 : 1) / (percent ? 100 : 1));
  const temporal = parseFormulaTemporalText(trimmed, ctx);
  return temporal ? numeric.fromNumber(temporal.serialNumber) : null;
}

/** DATEVALUE/TIMEVALUE reject number, percent and currency text. */
export function parseFormulaTemporalText(text: string, ctx: ValueConversionContext) {
  return parseTemporalInput(text, ctx.conversion.locale, ctx.conversion.dateOrder, {
    grammar: "formula", clock: ctx.clock, decimalSeparator: ctx.conversion.decimalSeparator,
  });
}

export function coerceScalarToNumeric(
  value: CellValue,
  ctx: ValueConversionContext,
): NumericValue | SpreadsheetError {
  const {numeric} = ctx.conversion;
  if (isError(value)) return value;
  if (typeof value === "number") return numeric.fromNumber(value);
  if (isNumericValue(value)) return value;
  if (typeof value === "boolean") return numeric.fromNumber(value ? 1 : 0);
  if (typeof value === "string") {
    const parsed = parseFormulaValueText(value, ctx);
    return parsed ?? new SpreadsheetError(ErrorType.VALUE);
  }
  return numeric.fromNumber(0);
}

export function coerceToNumeric(
  value: FormulaResult,
  ctx: ValueConversionContext,
): NumericValue | SpreadsheetError {
  if (isArrayLikeValue(value)) {
    const scalar = getArrayLikeScalarValue(value);
    return isError(scalar) ? scalar : coerceScalarToNumeric(scalar, ctx);
  }
  return coerceScalarToNumeric(value, ctx);
}

/** Excel formula number → text, independent of General display and canonical storage.
 * Round to 15 significant digits and use plain decimal when it fits 20 characters
 * excluding the sign. Otherwise scientific text has an explicit sign and at least
 * two exponent digits, with 15 mantissa digits (14 for three-digit exponents).
 * First round the binary value to 15 digits, then round that decimal digit string
 * half-up to the scientific budget, carrying into the exponent when necessary.
 */
export function formatNumberAsFormulaText(value: NumericValue, ctx: ValueConversionContext): string {
  const {numeric, decimalSeparator} = ctx.conversion;
  const raw = numeric.toApproxNumber(value);
  if (raw === 0) return "0";
  const absolute = Math.abs(raw);
  const sign = raw < 0 ? "-" : "";
  const [mantissa, exponentText] = absolute.toExponential(14).split("e");
  const digits = mantissa.replace(".", "").replace(/0+$/, "");
  const position = Number(exponentText) + 1;
  const plain = position <= 0 ? `0.${"0".repeat(-position)}${digits}`
    : position >= digits.length ? digits.padEnd(position, "0")
    : `${digits.slice(0, position)}.${digits.slice(position)}`;
  if (plain.length <= 20) return (sign + plain).replace(".", decimalSeparator);

  // Budget from the larger absolute exponent: JS log10 carries E+99 to E+100,
  // but can report -99 just below 1E-99 while toExponential(14) still has E-100.
  // Never use log10 to decide whether the rounded plain form fits.
  const budgetExponent = Math.max(Math.abs(Math.floor(Math.log10(absolute))), Math.abs(Number(exponentText)));
  let precision = 17 - Math.max(2, String(budgetExponent).length);
  let scientificDigits = digits;
  let exponent = Number(exponentText);
  while (scientificDigits.length > precision) {
    const rounded = (BigInt(scientificDigits.slice(0, precision))
      + (scientificDigits[precision] >= "5" ? 1n : 0n)).toString();
    if (rounded.length > precision) exponent++;
    scientificDigits = rounded.replace(/0+$/, "");
    // A carry can change the exponent's width; retain the rounded decimal value.
    precision = 17 - Math.max(2, String(Math.abs(exponent)).length);
  }
  const scientificMantissa = scientificDigits.length === 1 ? scientificDigits
    : `${scientificDigits[0]}.${scientificDigits.slice(1)}`;
  return `${sign}${scientificMantissa.replace(".", decimalSeparator)}E${exponent < 0 ? "-" : "+"}${String(Math.abs(exponent)).padStart(2, "0")}`;
}

export function coerceScalarToText(value: CellValue, ctx: ValueConversionContext): string {
  const {numeric} = ctx.conversion;
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return formatNumberAsFormulaText(numeric.fromNumber(value), ctx);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return formatNumberAsFormulaText(value, ctx);
  if (isError(value)) return value.toString();
  return "";
}

export function coerceToText(value: FormulaResult, ctx: ValueConversionContext): string {
  if (isArrayLikeValue(value)) {
    return coerceScalarToText(getArrayLikeTopLeftValue(value), ctx);
  }
  return coerceScalarToText(value, ctx);
}

/** Excel single-condition conversion. Text accepts TRUE/FALSE without trimming. */
export function coerceScalarToLogical(value: CellValue): boolean | SpreadsheetError {
  if (isError(value)) return value;
  if (value === null) return false;
  if (typeof value === "boolean") return value;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return value.value !== 0;
  if (value.toUpperCase() === "TRUE") return true;
  if (value.toUpperCase() === "FALSE") return false;
  return new SpreadsheetError(ErrorType.VALUE);
}

/** Scalar logical parameters use an array/reference's top-left, including errors. */
export function coerceToLogical(value: FormulaResult): boolean | SpreadsheetError {
  return coerceScalarToLogical(isArrayLikeValue(value) ? getArrayLikeTopLeftValue(value) : value);
}

/** CF/DV final rule results only; formula logical parameters use coerceToLogical. */
function isRuleFormulaCellResultTruthy(value: CellValue, numeric: NumericBackend): boolean {
  if (value === null || value === "" || value === false) return false;
  if (typeof value === "number") return value !== 0;
  if (isNumericValue(value)) return !numeric.isZero(value);
  if (isError(value)) return true;
  return true;
}

/** CF/DV final results only; do not use for formula logical parameters. */
export function isRuleFormulaResultTruthy(value: FormulaResult, numeric: NumericBackend): boolean {
  if (isArrayLikeValue(value)) {
    return isRuleFormulaCellResultTruthy(getArrayLikeTopLeftValue(value), numeric);
  }
  return isRuleFormulaCellResultTruthy(value, numeric);
}
