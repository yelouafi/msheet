import type { CellValue } from "../../core/types";
import type { TemporalInputKind } from "../../temporal";
import type {
  FormulaFunctionDefinition,
  FormulaFunctionParameter,
} from "../function-definition";
import { SpreadsheetError, ErrorType, isError } from "../../core/errors";
import { coerceScalarToText, coerceToNumeric, coerceToText } from "../coercion";
import {
  createVectorizedFunctionImplementation,
  type VectorizedFormulaFunctionArgument,
} from "../function-runner";
import {
  isNumericValue,
  parseNumericInputWithSeparators,
} from "../../numeric";
import { parseTemporalInput } from "../../temporal";

const MIN_RADIX = 2;
const MAX_RADIX = 36;
const MAX_BASE_VALUE = 2 ** 53;
const MAX_BASE_TEXT_LENGTH = 255;
type ConversionEvalContext = Parameters<FormulaFunctionDefinition["impl"]>[1];
type ConversionFunctionBase = Omit<FormulaFunctionDefinition, "impl" | "parameters">;

function defineVectorizedConversionFunction(
  definition: ConversionFunctionBase & {
    parameters?: readonly FormulaFunctionParameter[];
  },
  implementation: (
    args: readonly VectorizedFormulaFunctionArgument[],
    ctx: ConversionEvalContext,
  ) => CellValue,
): FormulaFunctionDefinition {
  const { parameters = [], ...baseDefinition } = definition;
  return {
    ...baseDefinition,
    parameters,
    impl: createVectorizedFunctionImplementation({
      parameters,
      implementation: (args, ctx) => implementation(args, ctx as ConversionEvalContext),
    }),
  };
}

function getBaseDigitValue(char: string): number {
  const code = char.charCodeAt(0);
  if (code >= 48 && code <= 57) return code - 48;
  if (code >= 65 && code <= 90) return code - 55;
  return -1;
}

function getTruncatedNumberArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: ConversionEvalContext,
): number | SpreadsheetError {
  const numeric = coerceToNumeric(value, ctx.numeric);
  if (isError(numeric)) return numeric;
  return Math.trunc(ctx.numeric.toApproxNumber(numeric));
}

function validateRadixValue(
  radix: number,
): number | SpreadsheetError {
  if (radix < MIN_RADIX || radix > MAX_RADIX) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  return radix;
}

function getBaseTextArg(
  value: ReturnType<Parameters<FormulaFunctionDefinition["impl"]>[2]>,
  ctx: ConversionEvalContext,
): string | SpreadsheetError {
  if (isError(value)) return value;
  const text = coerceToText(value, ctx.numeric).trim().toUpperCase();
  if (text.length > MAX_BASE_TEXT_LENGTH) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return text;
}

function getTemporalValue(
  value: CellValue,
  ctx: ConversionEvalContext,
): { serialNumber: number; kind: TemporalInputKind } | SpreadsheetError {
  if (typeof value === "number") {
    return { serialNumber: value, kind: "date-time" };
  }
  if (isNumericValue(value)) {
    return {
      serialNumber: ctx.numeric.toApproxNumber(value),
      kind: "date-time",
    };
  }
  if (typeof value !== "string") {
    return new SpreadsheetError(ErrorType.VALUE);
  }

  const temporal = parseTemporalInput(
    value,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
    ctx.now,
  );
  return temporal ?? new SpreadsheetError(ErrorType.VALUE);
}

function getTextOnlyTemporalValue(
  value: CellValue,
  ctx: ConversionEvalContext,
): { serialNumber: number; kind: TemporalInputKind } | SpreadsheetError {
  // MS docs: DATEVALUE and TIMEVALUE require text input; numeric input returns #VALUE!
  if (typeof value === "number" || isNumericValue(value)) {
    return new SpreadsheetError(ErrorType.VALUE);
  }
  return getTemporalValue(value, ctx);
}

const SECONDS_PER_DAY = 24 * 60 * 60;

function getTimeFraction(serialNumber: number): number {
  // Round-trip through whole seconds to avoid floating-point precision loss
  // that occurs when subtracting a large integer day offset from a combined serial.
  const totalSeconds = Math.round(serialNumber * SECONDS_PER_DAY);
  const secondsInDay = totalSeconds % SECONDS_PER_DAY;
  return secondsInDay / SECONDS_PER_DAY;
}

// Currency symbols that VALUE should strip before numeric parsing (mirrors Excel's behaviour).
// We strip a single leading symbol (e.g. "$", "€", "£", "¥") to allow "$1,000" → 1000.
const CURRENCY_PREFIX_RE = /^[+\-]?[$€£¥]/;

function parseScalarValue(
  value: CellValue,
  ctx: ConversionEvalContext,
): CellValue {
  if (typeof value === "number" || isNumericValue(value)) return value;

  const text = coerceScalarToText(value, ctx.numeric);

  // Try direct numeric parse first (handles plain numbers, percentages, scientific notation).
  const numeric = parseNumericInputWithSeparators(text, {
    locale: ctx.locale,
    decimalSeparator: ctx.decimalSeparator,
    thousandsSeparator: ctx.thousandsSeparator,
  });
  if (numeric) return numeric;

  // Try stripping a leading currency symbol and re-parsing (e.g. "$1,000" → 1000).
  if (CURRENCY_PREFIX_RE.test(text)) {
    const stripped = text.replace(/^([+\-]?)([$€£¥])/, "$1");
    const currencyNumeric = parseNumericInputWithSeparators(stripped, {
      locale: ctx.locale,
      decimalSeparator: ctx.decimalSeparator,
      thousandsSeparator: ctx.thousandsSeparator,
    });
    if (currencyNumeric) return currencyNumeric;
  }

  const temporal = parseTemporalInput(
    text,
    ctx.locale,
    ctx.dateOrderPreference ?? "browser",
    ctx.now,
  );
  if (temporal) return ctx.numeric.fromNumber(temporal.serialNumber);

  return new SpreadsheetError(ErrorType.VALUE);
}

// ---------------------------------------------------------------------------
// Engineering base-conversion helpers (BIN/DEC/HEX/OCT families + NUMBERVALUE)
// ---------------------------------------------------------------------------

/** Parse a signed two's-complement string in the given base (bit width = 10 digits). */
function parseTwosComplement(text: string, base: number): number {
  // Only digits valid for the base are accepted.
  const upper = text.toUpperCase();
  const parsed = parseInt(upper, base);
  if (isNaN(parsed)) return NaN;

  // Determine whether the MSB is set (negative value).
  const bitWidth = 10; // Excel always uses 10-digit two's complement
  const maxUnsigned = Math.pow(base, bitWidth);
  const halfUnsigned = maxUnsigned / 2;

  if (parsed >= halfUnsigned) {
    return parsed - maxUnsigned;
  }
  return parsed;
}

/** Validate that a string contains only valid digits for the given base. */
function isValidBaseString(text: string, base: number): boolean {
  if (text.length === 0 || text.length > 10) return false;
  const validChars = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ".slice(0, base);
  const upper = text.toUpperCase();
  for (const ch of upper) {
    if (!validChars.includes(ch)) return false;
  }
  return true;
}

/**
 * Format a signed integer in the given base using 10-digit two's complement for negatives.
 * Returns #NUM! (as SpreadsheetError) if places is provided but too small.
 */
function formatTwosComplement(
  value: number,
  base: number,
  places: number | null,
): string | SpreadsheetError {
  if (value < 0) {
    // Two's complement: add base^10 to get the unsigned representation.
    const unsigned = value + Math.pow(base, 10);
    return unsigned.toString(base).toUpperCase();
  }
  const encoded = value.toString(base).toUpperCase();
  if (places !== null) {
    if (places < 1 || places > 10) return new SpreadsheetError(ErrorType.NUM);
    if (places < encoded.length) return new SpreadsheetError(ErrorType.NUM);
    return encoded.padStart(places, "0");
  }
  return encoded;
}

/** Get the optional places argument (1..10). Returns null if not provided. */
function getPlacesValue(
  value: CellValue,
  ctx: ConversionEvalContext,
): number | SpreadsheetError {
  return getTruncatedNumberArg(value, ctx);
}

function convertBaseValue(
  inputValue: CellValue,
  placesValue: CellValue | null,
  hasPlacesArg: boolean,
  ctx: ConversionEvalContext,
  fromBase: number,
  toBase: number,
  decimalRange: [number, number],
): CellValue {
  const places = hasPlacesArg
    ? getPlacesValue(placesValue, ctx)
    : null;
  if (isError(places)) return places;

  if (fromBase === 10) {
    const number = getTruncatedNumberArg(inputValue, ctx);
    if (isError(number)) return number;
    if (number < decimalRange[0] || number > decimalRange[1]) {
      return new SpreadsheetError(ErrorType.NUM);
    }
    return formatTwosComplement(number, toBase, places);
  }

  const text = getBaseTextArg(inputValue, ctx);
  if (isError(text)) return text;
  if (!isValidBaseString(text, fromBase)) {
    return new SpreadsheetError(ErrorType.NUM);
  }
  const decimal = parseTwosComplement(text, fromBase);
  if (isNaN(decimal)) return new SpreadsheetError(ErrorType.NUM);

  if (toBase === 10) {
    return ctx.numeric.fromNumber(decimal);
  }

  if (decimal < decimalRange[0] || decimal > decimalRange[1]) {
    return new SpreadsheetError(ErrorType.NUM);
  }

  return formatTwosComplement(decimal, toBase, places);
}

/** Build a "fromBase -> toBase" function definition. */
function makeBaseConverter(
  id: string,
  canonicalName: string,
  fromBase: number,
  toBase: number,
  decimalRange: [number, number], // [min, max] in decimal for the from-base input
): FormulaFunctionDefinition {
  return defineVectorizedConversionFunction(
    {
      id,
      canonicalName,
      category: "conversion",
      localizedNames: { en: [canonicalName] },
      parameters: [
        fromBase === 10 ? { kind: "truncated" } : {},
        { optional: true },
      ],
    },
    ([inputValue, placesValue], ctx) => convertBaseValue(
      inputValue as CellValue,
      (placesValue ?? null) as CellValue | null,
      placesValue !== null,
      ctx,
      fromBase,
      toBase,
      decimalRange,
    ),
  );
}

export const CONVERSION_FUNCTIONS: FormulaFunctionDefinition[] = [
  // -------------------------------------------------------------------------
  // NUMBERVALUE
  // -------------------------------------------------------------------------
  defineVectorizedConversionFunction(
    {
      id: "numbervalue",
      canonicalName: "NUMBERVALUE",
      category: "conversion",
      localizedNames: { en: ["NUMBERVALUE"] },
      parameters: [
        {},
        { optional: true, defaultValue: "." },
        { optional: true, defaultValue: "," },
      ],
    },
    ([cell, decimalSepCell, groupSepCell], ctx) => {
      const text = coerceScalarToText(cell as CellValue, ctx.numeric);
      const decimalSep = coerceScalarToText(decimalSepCell as CellValue, ctx.numeric);
      if (decimalSep.length !== 1) return new SpreadsheetError(ErrorType.VALUE);
      const groupSep = coerceScalarToText(groupSepCell as CellValue, ctx.numeric);
      if (groupSep.length !== 1) return new SpreadsheetError(ErrorType.VALUE);

      if (decimalSep === groupSep) {
        return new SpreadsheetError(ErrorType.VALUE);
      }

      if (text.length === 0) return new SpreadsheetError(ErrorType.VALUE);

      let percentCount = 0;
      let trimmed = text;
      while (trimmed.endsWith("%")) {
        percentCount++;
        trimmed = trimmed.slice(0, -1);
      }

      const DECIMAL_PLACEHOLDER = "\x00";
      const stripped = trimmed
        .split(decimalSep).join(DECIMAL_PLACEHOLDER)
        .split(groupSep).join("")
        .split(DECIMAL_PLACEHOLDER).join(".");

      if (stripped.length === 0) return new SpreadsheetError(ErrorType.VALUE);

      const number = Number(stripped);
      if (isNaN(number)) return new SpreadsheetError(ErrorType.VALUE);

      const result = percentCount > 0 ? number / Math.pow(100, percentCount) : number;
      return ctx.numeric.fromNumber(result);
    },
  ),

  // -------------------------------------------------------------------------
  // BIN2xxx
  // -------------------------------------------------------------------------
  makeBaseConverter("bin2dec", "BIN2DEC", 2, 10, [-512, 511]),
  makeBaseConverter("bin2hex", "BIN2HEX", 2, 16, [-512, 511]),
  makeBaseConverter("bin2oct", "BIN2OCT", 2, 8, [-512, 511]),

  // -------------------------------------------------------------------------
  // DEC2xxx
  // -------------------------------------------------------------------------
  makeBaseConverter("dec2bin", "DEC2BIN", 10, 2, [-512, 511]),
  makeBaseConverter("dec2hex", "DEC2HEX", 10, 16, [-549755813888, 549755813887]),
  makeBaseConverter("dec2oct", "DEC2OCT", 10, 8, [-536870912, 536870911]),

  // -------------------------------------------------------------------------
  // HEX2xxx
  // -------------------------------------------------------------------------
  makeBaseConverter("hex2bin", "HEX2BIN", 16, 2, [-512, 511]),
  makeBaseConverter("hex2dec", "HEX2DEC", 16, 10, [-549755813888, 549755813887]),
  makeBaseConverter("hex2oct", "HEX2OCT", 16, 8, [-536870912, 536870911]),

  // -------------------------------------------------------------------------
  // OCT2xxx
  // -------------------------------------------------------------------------
  makeBaseConverter("oct2bin", "OCT2BIN", 8, 2, [-512, 511]),
  makeBaseConverter("oct2dec", "OCT2DEC", 8, 10, [-536870912, 536870911]),
  makeBaseConverter("oct2hex", "OCT2HEX", 8, 16, [-536870912, 536870911]),

  // -------------------------------------------------------------------------
  // Existing functions
  // -------------------------------------------------------------------------
  defineVectorizedConversionFunction(
    {
      id: "base",
      canonicalName: "BASE",
      category: "conversion",
      localizedNames: {
        en: ["BASE"],
        fr: ["BASE"],
      },
      parameters: [
        { kind: "truncated" },
        { kind: "count" },
        { kind: "count", optional: true, defaultValue: 0 },
      ],
    },
    ([number, radix, minLength]) => {
      const baseRadix = validateRadixValue(radix as number);
      if (isError(baseRadix)) return baseRadix;

      const baseNumber = number as number;
      const baseMinLength = minLength as number;
      if (
        baseNumber < 0
        || baseNumber >= MAX_BASE_VALUE
        || baseMinLength < 0
        || baseMinLength > MAX_BASE_TEXT_LENGTH
      ) {
        return new SpreadsheetError(ErrorType.NUM);
      }

      const encoded = baseNumber.toString(baseRadix).toUpperCase();
      return baseMinLength > encoded.length
        ? encoded.padStart(baseMinLength, "0")
        : encoded;
    },
  ),
  defineVectorizedConversionFunction(
    {
      id: "decimal",
      canonicalName: "DECIMAL",
      category: "conversion",
      localizedNames: {
        en: ["DECIMAL"],
        fr: ["DECIMAL"],
      },
      parameters: [{}, { kind: "count" }],
    },
    ([textValue, radix], ctx) => {
      const text = getBaseTextArg(textValue as CellValue, ctx);
      if (isError(text)) return text;
      if (text.length === 0) return new SpreadsheetError(ErrorType.VALUE);

      const baseRadix = validateRadixValue(radix as number);
      if (isError(baseRadix)) return baseRadix;

      let result = 0;
      for (const char of text) {
        const digit = getBaseDigitValue(char);
        if (digit < 0 || digit >= baseRadix) {
          return new SpreadsheetError(ErrorType.NUM);
        }
        result = (result * baseRadix) + digit;
        if (!Number.isFinite(result) || result >= MAX_BASE_VALUE) {
          return new SpreadsheetError(ErrorType.NUM);
        }
      }

      return ctx.numeric.fromNumber(result);
    },
  ),
  defineVectorizedConversionFunction(
    {
      id: "value",
      canonicalName: "VALUE",
      category: "conversion",
      localizedNames: {
        en: ["VALUE"],
        fr: ["CNUM"],
      },
      parameters: [{}],
    },
    ([value], ctx) => parseScalarValue(value as CellValue, ctx),
  ),
  defineVectorizedConversionFunction(
    {
      id: "datevalue",
      canonicalName: "DATEVALUE",
      category: "conversion",
      localizedNames: {
        en: ["DATEVALUE"],
        fr: ["DATEVAL"],
      },
      parameters: [{}],
    },
    ([value], ctx) => {
      const temporal = getTextOnlyTemporalValue(value as CellValue, ctx);
      if (isError(temporal)) return temporal;
      if (temporal.kind === "time") return new SpreadsheetError(ErrorType.VALUE);
      return ctx.numeric.fromNumber(Math.floor(temporal.serialNumber));
    },
  ),
  defineVectorizedConversionFunction(
    {
      id: "timevalue",
      canonicalName: "TIMEVALUE",
      category: "conversion",
      localizedNames: {
        en: ["TIMEVALUE"],
        fr: ["TEMPSVAL"],
      },
      parameters: [{}],
    },
    ([value], ctx) => {
      const temporal = getTextOnlyTemporalValue(value as CellValue, ctx);
      if (isError(temporal)) return temporal;
      return ctx.numeric.fromNumber(getTimeFraction(temporal.serialNumber));
    },
  ),
];
