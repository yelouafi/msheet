import type { CellValue } from "@msheet/core/types";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import type { NumericBackend, NumericValue } from "@msheet/core/numeric";
import { parseNumericInputDetailsWithResolvedSeparators, resolveNumericSeparators, isNumericValue } from "@msheet/core/numeric";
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
  readonly now?: Date;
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
    currencySymbol: settings.currencySymbol ?? ""});
}

/** L2a implicit/criteria grammar: numbers only. VALUE's full composition follows in L2b. */
export function parseFormulaNumberText(text: string, ctx: ValueConversionContext): NumericValue | null {
  const {numeric, decimalSeparator, thousandsSeparator} = ctx.conversion;
  // Most formula arguments are ASCII numbers or ordinary words. No locale resolution
  // or temporal parsing is needed on this path; parseText also rejects empty text.
  if (decimalSeparator === "." && !text.includes(thousandsSeparator)) return numeric.parseText(text);
  if (text.includes("%")) return null;
  return parseValueNumberText(text, ctx);
}

/** Existing VALUE numeric grammar, including percent; no implicit temporal fallback. */
export function parseValueNumberText(text: string, ctx: ValueConversionContext): NumericValue | null {
  const parsed = parseNumericInputDetailsWithResolvedSeparators(text, ctx.conversion);
  return parsed ? ctx.conversion.numeric.fromNumber(parsed.value.value) : null;
}

/** Existing DATEVALUE/TIMEVALUE and date-pack fallback entry point. */
export function parseFormulaTemporalText(text: string, ctx: ValueConversionContext) {
  return parseTemporalInput(text, ctx.conversion.locale, ctx.conversion.dateOrder, ctx.now);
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
    const parsed = parseFormulaNumberText(value, ctx);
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
