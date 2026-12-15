import {normalizeLocaleSetting, resolveSettingsLocaleDefaults} from "./locale-settings";

export interface NumberValue {
  kind: "number";
  value: number;
}

export type NumericValue = NumberValue;

export interface NumericBackend {
  readonly id: NumericValue["kind"];
  readonly parseInput: (text: string) => NumericValue | null;
  readonly parseFormulaLiteral: (text: string) => NumericValue | null;
  readonly parseText: (text: string) => NumericValue | null;
  readonly fromNumber: (value: number) => NumericValue;
  readonly toApproxNumber: (value: NumericValue) => number;
  readonly toCanonicalString: (value: NumericValue) => string;
  readonly add: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly sub: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly mul: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly div: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly mod: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly pow: (a: NumericValue, b: NumericValue) => NumericValue;
  readonly abs: (value: NumericValue) => NumericValue;
  readonly floor: (value: NumericValue) => NumericValue;
  readonly round: (value: NumericValue, places: number) => NumericValue;
  readonly compare: (a: NumericValue, b: NumericValue) => -1 | 0 | 1;
  readonly equals: (a: NumericValue, b: NumericValue) => boolean;
  readonly isZero: (value: NumericValue) => boolean;
  readonly isInteger: (value: NumericValue) => boolean;
}

export interface NumericSeparatorSettings {
  locale?: string;
  decimalSeparator?: string;
  thousandsSeparator?: string;
}

export interface ParsedNumericInputDetails {
  value: NumberValue;
  isPercent: boolean;
  fractionDigits: number;
}

class NumericBackendError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "NumericBackendError";
  }
}

const NUMERIC_LITERAL_RE = /^[+-]?(?:(?:\d+\.?\d*)|(?:\.\d+))(?:[eE][+-]?\d+)?$/;
const GENERAL_PRECISION = 15;
const numericSeparatorCache = new Map<string, { decimalSeparator: string; thousandsSeparator: string }>();

function shiftBase10(value: number, exponent: number): number {
  if (value === 0) return 0;
  const [mantissa, sourceExponent = "0"] = value.toString().split("e");
  return Number(`${mantissa}e${Number(sourceExponent) + exponent}`);
}

function normalizeSignedZero(value: number): number {
  return Object.is(value, -0) ? 0 : value;
}

function stripTrailingZeros(text: string): string {
  if (!text.includes(".")) return text;
  return text.replace(/(?:\.0+|(\.\d*?[1-9])0+)$/, "$1");
}

function normalizeExponent(text: string): string {
  const [mantissa, exponent] = text.split(/e/i);
  if (!exponent) return stripTrailingZeros(text);
  const normalizedMantissa = stripTrailingZeros(mantissa);
  const normalizedExponent = String(Number(exponent));
  return `${normalizedMantissa}e${normalizedExponent}`;
}

function resolveAutoNumericSeparators(locale?: string): { decimalSeparator: string; thousandsSeparator: string } {
  // Resolve an omitted host locale each time; only explicit locale strings cache.
  const cacheKey = typeof locale === "string"
    ? normalizeLocaleSetting(locale) : new Intl.NumberFormat(locale).resolvedOptions().locale;
  const fixed = resolveSettingsLocaleDefaults(cacheKey);
  if (fixed) return {decimalSeparator: fixed.decimalSeparator, thousandsSeparator: fixed.thousandsSeparator};
  const cached = numericSeparatorCache.get(cacheKey);
  if (cached) return cached;

  const parts = new Intl.NumberFormat(cacheKey).formatToParts(12345.6);
  const resolved = {
    decimalSeparator: parts.find((part) => part.type === "decimal")?.value ?? ".",
    thousandsSeparator: parts.find((part) => part.type === "group")?.value ?? ",",
  };
  numericSeparatorCache.set(cacheKey, resolved);
  // Locale aliases/extensions are caller-controlled; keep the retained set bounded.
  if (numericSeparatorCache.size > 64) numericSeparatorCache.delete(numericSeparatorCache.keys().next().value!);
  return resolved;
}

export function resolveNumericSeparators(
  settings: NumericSeparatorSettings = {},
): { decimalSeparator: string; thousandsSeparator: string } {
  const auto = resolveAutoNumericSeparators(settings.locale);
  const decimalSeparator = settings.decimalSeparator || auto.decimalSeparator;
  let thousandsSeparator = settings.thousandsSeparator || auto.thousandsSeparator;
  if (thousandsSeparator === decimalSeparator) {
    thousandsSeparator = "";
  }
  return { decimalSeparator, thousandsSeparator };
}

function formatGeneralNumber(value: number): string {
  const normalized = normalizeSignedZero(value);
  if (normalized === 0) return "0";
  return normalizeExponent(normalized.toPrecision(GENERAL_PRECISION));
}

type NumericPatternPart = {kind: "digit"; placeholder: string} | {kind: "literal"; text: string};

function parseDigitPattern(pattern: string): NumericPatternPart[] {
  return (pattern.match(/[0#?]|[^0#?]+/g) ?? []).map(text =>
    /^[0#?]$/.test(text) ? {kind: "digit", placeholder: text} : {kind: "literal", text});
}

function digitWidth(parts: NumericPatternPart[]): number {
  return parts.filter(part => part.kind === "digit").length;
}

interface StandardNumberFormat {
  kind: "standard";
  prefix: string;
  suffix: string;
  scale: number;
  useGrouping: boolean;
  integerPlaceholders: NumericPatternPart[];
  fractionPlaceholders: NumericPatternPart[];
  hasDecimalPoint: boolean;
}

interface ScientificNumberFormat {
  kind: "scientific";
  prefix: string;
  suffix: string;
  integerDigits: number;
  minIntegerDigits: number;
  minFractionDigits: number;
  maxFractionDigits: number;
  exponentDigits: number;
  showPositiveExponentSign: boolean;
}

interface FractionNumberFormat {
  kind: "fraction";
  prefix: string;
  suffix: string;
  scale: number;
  useGrouping: boolean;
  hasWholePart: boolean;
  wholePlaceholders: NumericPatternPart[];
  separator: string;
  numeratorPlaceholders: NumericPatternPart[];
  denominatorPlaceholders: NumericPatternPart[];
  numeratorDigits: number;
  denominatorDigits: number;
  fixedDenominator?: number;
}

type DisplayNumberFormat =
  | StandardNumberFormat
  | ScientificNumberFormat
  | FractionNumberFormat;

function countTrailingCommas(text: string): { core: string; count: number } {
  const trailing = text.match(/,+$/)?.[0].length ?? 0;
  return {
    core: text.slice(0, text.length - trailing),
    count: trailing,
  };
}

function parseScientificNumberFormat(
  pattern: string,
): ScientificNumberFormat | null {
  const match = pattern.match(/^([^#0?,.E]*)([0#?]+)(?:\.([#0?]+))?E(\+?)(0+)([^#0?,.E]*)$/i);
  if (!match) return null;

  const [, prefix, integerPart, fractionPart = "", exponentSign, exponentDigits, suffix] = match;
  return {
    kind: "scientific",
    prefix,
    // Excel emits scientific percent signs literally, without scaling.
    suffix,
    integerDigits: integerPart.length,
    minIntegerDigits: [...integerPart].filter((ch) => ch === "0").length,
    minFractionDigits: [...fractionPart].filter((ch) => ch === "0").length,
    maxFractionDigits: fractionPart.length,
    exponentDigits: exponentDigits.length,
    showPositiveExponentSign: exponentSign === "+",
  };
}

function parseStandardNumberFormat(
  pattern: string,
): StandardNumberFormat | null {
  const match = pattern.match(/^([^#0?,.E/]*)([?#0](?:[^.E/]*[?#0])?,*)(?:\.([?#0](?:[^.E/]*[?#0])?,*))?([^#0?,.E/]*)$/);
  if (!match) return null;

  const [, prefix, integerPart, fractionPart = "", suffix] = match;
  const integerInfo = countTrailingCommas(integerPart);
  const fractionInfo = countTrailingCommas(fractionPart);
  if (!/[#0?]/.test(integerInfo.core)) return null;

  return {
    kind: "standard",
    prefix,
    suffix,
    scale: Math.pow(100, (pattern.match(/%/g) ?? []).length) / Math.pow(1000, integerInfo.count + fractionInfo.count),
    useGrouping: integerInfo.core.includes(","),
    integerPlaceholders: parseDigitPattern(integerInfo.core.replace(/,/g, "")),
    fractionPlaceholders: parseDigitPattern(fractionInfo.core.replace(/,/g, "")),
    hasDecimalPoint: pattern.includes("."),
  };
}

function parseFractionNumberFormat(
  pattern: string,
): FractionNumberFormat | null {
  const match = pattern.match(/^([^#0?,.E/]*)([?#0,]+)?(\s+)?([?#0]+)\/([?#0]+|\d+)(%*)([^#0?,.E/]*)$/);
  if (!match) return null;

  const [
    ,
    prefix,
    wholePart = "",
    separator = "",
    numeratorPart,
    denominatorPart,
    percentSuffix,
    trailingSuffix = "",
  ] = match;
  const wholeInfo = countTrailingCommas(wholePart);
  if (wholeInfo.core && !/[#0?]/.test(wholeInfo.core)) return null;

  const fixedDenominator = /^\d+$/.test(denominatorPart)
    ? Number(denominatorPart)
    : undefined;
  if (fixedDenominator !== undefined && (!Number.isFinite(fixedDenominator) || fixedDenominator <= 0)) {
    return null;
  }

  return {
    kind: "fraction",
    prefix,
    suffix: `${percentSuffix}${trailingSuffix}`,
    scale: Math.pow(100, (pattern.match(/%/g) ?? []).length) / Math.pow(1000, wholeInfo.count),
    useGrouping: wholeInfo.core.includes(","),
    hasWholePart: wholePart !== "",
    wholePlaceholders: parseDigitPattern(wholeInfo.core.replace(/,/g, "")),
    separator,
    numeratorPlaceholders: parseDigitPattern(numeratorPart),
    denominatorPlaceholders: parseDigitPattern(denominatorPart),
    numeratorDigits: numeratorPart.length,
    denominatorDigits: denominatorPart.length,
    fixedDenominator,
  };
}

/** Protect quoted literals while transforming numeric placeholders. The marker
 * is absent from the input; restoration can preserve syntax or decode literals. */
export function protectNumericFormatLiterals(pattern: string) {
  let marker = "\u0000";
  while (pattern.includes(marker)) marker += "\u0000";
  const literals = new Map<string, string>();
  const protectedPattern = pattern.replace(/\\.|"[^"]*"/g, raw => {
    const key = literals.size.toString(2).replace(/0/g, "a").replace(/1/g, "b");
    literals.set(key, raw);
    return marker + key + marker;
  });
  return {pattern: protectedPattern, restore(text: string, decode = false) {
    return text.replace(new RegExp(marker + "([ab]+)" + marker, "g"), (_, key: string) => {
      const literal = literals.get(key)!;
      return decode ? (literal.startsWith("\\") ? literal.slice(1) : literal.slice(1, -1)) : literal;
    });
  }};
}

function parseSimpleNumberFormat(pattern: string): DisplayNumberFormat | null {
  if (pattern.includes('"') || pattern.includes("\\")) {
    const literals = protectNumericFormatLiterals(pattern);
    const format = parseSimpleNumberFormat(literals.pattern);
    if (format) {
      format.prefix = literals.restore(format.prefix, true);
      format.suffix = literals.restore(format.suffix, true);
      // Only standard digit patterns can contain literal markers; fraction and scientific patterns cannot.
      if (format.kind === "standard") {
        for (const part of [...format.integerPlaceholders, ...format.fractionPlaceholders]) {
          if (part.kind === "literal") part.text = literals.restore(part.text, true);
        }
      }
    }
    return format;
  }
  return (
    parseScientificNumberFormat(pattern)
    ?? parseFractionNumberFormat(pattern)
    ?? parseStandardNumberFormat(pattern)
  );
}

// Display may format the original and marked numeric patterns for every cell.
// Cache only completed parses: literal restoration mutates the recursive parse.
const displayNumberFormatCache = new Map<string, DisplayNumberFormat | null>();
function getDisplayNumberFormat(pattern: string): DisplayNumberFormat | null {
  const cached = displayNumberFormatCache.get(pattern);
  if (cached !== undefined) return cached;
  const format = parseSimpleNumberFormat(pattern);
  if (pattern.length <= 4096) {
    if (displayNumberFormatCache.size >= 128) displayNumberFormatCache.delete(displayNumberFormatCache.keys().next().value!);
    displayNumberFormatCache.set(pattern, format);
  }
  return format;
}

/** Scaling of a parsed numeric pattern, excluding scientific notation. */
export function readNumberFormatScale(pattern: string): number | undefined {
  const format = parseSimpleNumberFormat(pattern);
  return format && format.kind !== "scientific" ? format.scale : undefined;
}

/** Unsigned decimal rendering shared by standard formats, scientific mantissas,
 * fraction whole parts and FIXED/DOLLAR's rounding to the left of the decimal. `value` must be non-negative;
 * callers add the sign. */
export function formatRoundedNumber(value: number, fractionDigits: number, scale: number): string {
  if (value === 0 || scale === 0) {
    return fractionDigits > 0 ? `0.${"0".repeat(fractionDigits)}` : "0";
  }
  // Standard formats scale by powers of ten. Move the decimal point in text
  // so even the largest finite value can be scaled without overflowing a double.
  const [mantissa, exponent = "0"] = value.toExponential().split("e");
  return formatRoundedDecimal(mantissa, 1 + Number(exponent) + Math.round(Math.log10(scale)), fractionDigits);
}

function formatRoundedDecimal(mantissa: string, decimalPosition: number, fractionDigits: number): string {
  const sourceDigits = mantissa.replace(".", "");
  let digits = sourceDigits.slice(0, GENERAL_PRECISION);
  // Excel first rounds the shortest round-trip decimal to 15 significant
  // digits, then rounds that decimal again to the format's requested places.
  if ((sourceDigits[GENERAL_PRECISION] ?? "0") >= "5") {
    digits = String(BigInt(digits) + 1n);
    if (digits.length > GENERAL_PRECISION) {
      decimalPosition += 1;
      digits = digits.slice(0, GENERAL_PRECISION);
    }
  }
  const integerPart = decimalPosition > 0 ? digits.slice(0, decimalPosition).padEnd(decimalPosition, "0") : "0";
  const fractionPart = decimalPosition > 0 ? digits.slice(decimalPosition) : "0".repeat(-decimalPosition) + digits;

  if (fractionDigits < 0) {
    const places = -fractionDigits;
    if (places > integerPart.length) return "0";
    let left = integerPart.slice(0, integerPart.length - places) || "0";
    if (integerPart[integerPart.length - places] >= "5") left = String(BigInt(left) + 1n);
    return left === "0" ? "0" : left + "0".repeat(places);
  }

  // Round decimal digits half away from zero, carrying into the integer.
  let fixedDigits = integerPart + fractionPart.slice(0, fractionDigits).padEnd(fractionDigits, "0");
  if ((fractionPart[fractionDigits] ?? "0") >= "5") {
    fixedDigits = String(BigInt(fixedDigits) + 1n).padStart(fixedDigits.length, "0");
  }
  return fractionDigits > 0
    ? `${fixedDigits.slice(0, -fractionDigits)}.${fixedDigits.slice(-fractionDigits)}`
    : fixedDigits;
}

function trimOptionalFractionDigits(
  fractionPart: string,
  minFractionDigits: number,
  maxFractionDigits: number,
): string {
  let next = fractionPart;
  if (maxFractionDigits > minFractionDigits) {
    next = next.replace(/0+$/, "");
  }

  while (next.length < minFractionDigits) {
    next += "0";
  }

  return next;
}

function greatestCommonDivisor(a: number, b: number): number {
  let left = Math.abs(a);
  let right = Math.abs(b);
  while (right !== 0) {
    const next = left % right;
    left = right;
    right = next;
  }
  return left || 1;
}

function approximateFraction(
  value: number,
  maxDenominator: number,
): { numerator: number; denominator: number } {
  let bestNumerator = 0;
  let bestDenominator = 1;
  let bestError = Number.POSITIVE_INFINITY;

  for (let denominator = 1; denominator <= maxDenominator; denominator++) {
    const numerator = Math.round(value * denominator);
    const error = Math.abs(value - (numerator / denominator));
    if (error < bestError) {
      bestNumerator = numerator;
      bestDenominator = denominator;
      bestError = error;
      if (error === 0) break;
    }
  }

  if (bestNumerator === 0) {
    return { numerator: 0, denominator: 1 };
  }

  const divisor = greatestCommonDivisor(bestNumerator, bestDenominator);
  return {
    numerator: bestNumerator / divisor,
    denominator: bestDenominator / divisor,
  };
}

/** Assign digits before grouping so literals never consume a digit position. */
function renderIntegerPattern(
  rawDigits: string, parts: NumericPatternPart[], thousandsSeparator: string,
): string {
  const digits = rawDigits === "0" ? "" : rawDigits;
  const width = digitWidth(parts);
  const overflow = Math.max(0, digits.length - width);
  const rendered: {text: string; digit: boolean}[] = [...digits.slice(0, overflow)]
    .map(text => ({text, digit: true}));
  let index = 0;
  for (const part of parts) {
    if (part.kind === "literal") {rendered.push({text: part.text, digit: false}); continue;}
    const digitIndex = digits.length - width + index++;
    const text = digitIndex >= 0 ? digits[digitIndex]
      : part.placeholder === "0" ? "0" : part.placeholder === "?" ? " " : "";
    rendered.push({text, digit: text !== ""});
  }
  let remaining = rendered.filter(part => part.digit).length;
  let previousDigit = "";
  return rendered.map(part => {
    if (!part.digit) return part.text;
    const boundary = previousDigit !== "" && remaining % 3 === 0 && thousandsSeparator
      ? (previousDigit === " " || part.text === " " ? " " : thousandsSeparator) : "";
    remaining--;
    previousDigit = part.text;
    return boundary + part.text;
  }).join("");
}

function renderFractionPattern(digits: string, parts: NumericPatternPart[]): string {
  const significantLength = digits.replace(/0+$/, "").length;
  let index = 0;
  return parts.map(part => {
    if (part.kind === "literal") return part.text;
    const position = index++;
    return position < significantLength || part.placeholder === "0"
      ? digits[position] : part.placeholder === "?" ? " " : "";
  }).join("");
}

function formatFractionNumber(
  value: number,
  format: FractionNumberFormat,
  thousandsSeparator: string,
): string {
  const sign = value < 0 ? "-" : "";
  const scaled = Math.abs(value) * format.scale;
  const wholeValue = format.hasWholePart ? Math.floor(scaled) : 0;
  const fractionalValue = format.hasWholePart ? scaled - wholeValue : scaled;

  const approximated = format.fixedDenominator
    ? {
        numerator: Math.round(fractionalValue * format.fixedDenominator),
        denominator: format.fixedDenominator,
      }
    : approximateFraction(
        fractionalValue,
        Math.max(1, Math.pow(10, format.denominatorDigits) - 1),
      );

  let whole = wholeValue;
  let numerator = approximated.numerator;
  let denominator = approximated.denominator;

  if (denominator !== 0 && numerator === denominator) {
    whole += 1;
    numerator = 0;
  }

  if (!format.hasWholePart && format.fixedDenominator) {
    numerator = Math.round(scaled * format.fixedDenominator);
    denominator = format.fixedDenominator;
  } else if (!format.hasWholePart) {
    const improper = approximateFraction(
      scaled,
      Math.max(1, Math.pow(10, format.denominatorDigits) - 1),
    );
    numerator = improper.numerator;
    denominator = improper.denominator;
  }

  if (!format.fixedDenominator && numerator !== 0) {
    const divisor = greatestCommonDivisor(numerator, denominator);
    numerator /= divisor;
    denominator /= divisor;
  }

  if (format.hasWholePart && numerator === 0) {
    const wholeText = renderIntegerPattern(formatRoundedNumber(whole, 0, 1), format.wholePlaceholders,
      format.useGrouping ? thousandsSeparator : "") || "0";
    const padding = " ".repeat(format.separator.length + format.numeratorDigits + 1 + format.denominatorDigits);
    return `${sign}${format.prefix}${wholeText}${padding}${format.suffix}`;
  }

  if (!format.hasWholePart && numerator % denominator === 0) {
    return `${sign}${format.prefix}${formatRoundedNumber(numerator / denominator, 0, 1)}${format.suffix}`;
  }

  const numeratorText = renderIntegerPattern(String(numerator), format.numeratorPlaceholders, "");
  const paddedDenominator = format.fixedDenominator ? String(denominator)
    : renderIntegerPattern(String(denominator), format.denominatorPlaceholders, "");
  // Denominator ? padding is on the right; # positions reserve no space.
  const denominatorText = paddedDenominator.trimStart()
    + " ".repeat(paddedDenominator.length - paddedDenominator.trimStart().length);
  const wholeText = format.hasWholePart
    ? renderIntegerPattern(formatRoundedNumber(whole, 0, 1), format.wholePlaceholders,
      format.useGrouping ? thousandsSeparator : "") + format.separator
    : "";
  return `${sign}${format.prefix}${wholeText}${numeratorText}/${denominatorText}${format.suffix}`;
}

function assertFiniteNumber(value: number, operation: string): number {
  if (!Number.isFinite(value)) {
    throw new NumericBackendError(`${operation} produced a non-finite number`);
  }
  return normalizeSignedZero(value);
}

function wrapNumber(value: number, operation: string): NumberValue {
  return {
    kind: "number",
    value: assertFiniteNumber(value, operation),
  };
}

function parseFiniteNumber(text: string): NumberValue | null {
  const trimmed = text.trim();
  if (!NUMERIC_LITERAL_RE.test(trimmed)) return null;
  const parsed = Number(trimmed);
  return Number.isFinite(parsed) ? wrapNumber(parsed, "parse") : null;
}

function normalizeLocalizedMantissa(
  text: string,
  decimalSeparator: string,
  thousandsSeparator: string,
): string | null {
  const signMatch = text.match(/^([+-]?)(.*)$/);
  if (!signMatch) return null;

  const [, sign, unsignedText] = signMatch;
  if (unsignedText === "") return null;

  let integerPart = unsignedText;
  let fractionPart: string | undefined;

  if (decimalSeparator) {
    const decimalParts = unsignedText.split(decimalSeparator);
    if (decimalParts.length > 2) return null;
    if (decimalParts.length === 2) {
      [integerPart, fractionPart] = decimalParts;
    }
  }

  if (
    thousandsSeparator
    && integerPart.includes(thousandsSeparator)
  ) {
    const groups = integerPart.split(thousandsSeparator);
    if (groups.some((group) => group === "")) return null;
    const [firstGroup = "", ...restGroups] = groups;
    if (!/^\d{1,3}$/.test(firstGroup)) return null;
    if (restGroups.some((group) => !/^\d{3}$/.test(group))) return null;
    integerPart = groups.join("");
  } else if (integerPart !== "" && !/^\d+$/.test(integerPart)) {
    return null;
  }

  if (fractionPart !== undefined) {
    if (thousandsSeparator && fractionPart.includes(thousandsSeparator)) return null;
    if (!/^\d*$/.test(fractionPart)) return null;
    if (integerPart === "" && fractionPart === "") return null;
    return `${sign}${integerPart === "" ? "0" : integerPart}.${fractionPart}`;
  }

  if (integerPart === "") return null;
  return `${sign}${integerPart}`;
}

function countLocalizedFractionDigits(
  text: string,
  decimalSeparator: string,
): number {
  if (!decimalSeparator) return 0;
  const decimalIndex = text.indexOf(decimalSeparator);
  if (decimalIndex < 0) return 0;
  return text.length - decimalIndex - decimalSeparator.length;
}

export function parseNumericInputDetailsWithSeparators(
  text: string,
  settings: NumericSeparatorSettings = {},
): ParsedNumericInputDetails | null {
  return parseNumericInputDetailsWithResolvedSeparators(text, resolveNumericSeparators(settings));
}

/** For formula hosts that resolve settings once per evaluation snapshot. */
export function parseNumericInputDetailsWithResolvedSeparators(
  text: string,
  separators: { readonly decimalSeparator: string; readonly thousandsSeparator: string },
): ParsedNumericInputDetails | null {
  const trimmed = text.trim();
  if (trimmed === "") return null;

  const isPercent = trimmed.endsWith("%");
  const numericPortion = isPercent
    ? trimmed.slice(0, -1).trimEnd()
    : trimmed;
  if (numericPortion === "") return null;

  const exponentMatch = numericPortion.match(/^(.*?)([eE][+-]?\d+)?$/);
  if (!exponentMatch) return null;

  const [, mantissaText, exponentText = ""] = exponentMatch;
  const { decimalSeparator, thousandsSeparator } = separators;
  const normalizedMantissa = normalizeLocalizedMantissa(
    mantissaText,
    decimalSeparator,
    thousandsSeparator,
  );
  if (normalizedMantissa === null) return null;

  // Preserve the non-percent parser boundary: an overflowing number part is text.
  if (isPercent && !parseFiniteNumber(`${normalizedMantissa}${exponentText}`)) return null;

  // Shift the decimal literal before converting to binary; dividing an already
  // rounded double by 100 can introduce an extra ulp (e.g. 56.7%).
  const normalized = isPercent
    ? `${normalizedMantissa}e${Number(exponentText.slice(1) || "0") - 2}`
    : `${normalizedMantissa}${exponentText}`;
  const parsed = parseFiniteNumber(normalized);
  if (!parsed) return null;

  return {
    value: parsed,
    isPercent,
    fractionDigits: countLocalizedFractionDigits(mantissaText, decimalSeparator),
  };
}

export function parseNumericInputWithSeparators(
  text: string,
  settings: NumericSeparatorSettings = {},
): NumberValue | null {
  return parseNumericInputDetailsWithSeparators(text, settings)?.value ?? null;
}

function roundHalfAwayFromZero(value: number, places: number): number {
  const sign = value < 0 ? -1 : 1;
  const shifted = shiftBase10(Math.abs(value), places);
  const rounded = Math.round(shifted);
  return sign * shiftBase10(rounded, -places);
}

export const numberBackend = Object.freeze({
  id: "number",

  parseInput(text) {
    return parseFiniteNumber(text);
  },

  parseFormulaLiteral(text) {
    return parseFiniteNumber(text);
  },

  parseText(text) {
    return parseFiniteNumber(text);
  },

  fromNumber(value) {
    return wrapNumber(value, "fromNumber");
  },

  toApproxNumber(value) {
    return value.value;
  },

  toCanonicalString(value) {
    return formatGeneralNumber(value.value);
  },

  add(a, b) {
    return wrapNumber(a.value + b.value, "add");
  },

  sub(a, b) {
    return wrapNumber(a.value - b.value, "sub");
  },

  mul(a, b) {
    return wrapNumber(a.value * b.value, "mul");
  },

  div(a, b) {
    return wrapNumber(a.value / b.value, "div");
  },

  mod(a, b) {
    return wrapNumber(a.value - (b.value * Math.floor(a.value / b.value)), "mod");
  },

  pow(a, b) {
    return wrapNumber(Math.pow(a.value, b.value), "pow");
  },

  abs(value) {
    return wrapNumber(Math.abs(value.value), "abs");
  },

  floor(value) {
    return wrapNumber(Math.floor(value.value), "floor");
  },

  round(value, places) {
    return wrapNumber(roundHalfAwayFromZero(value.value, places), "round");
  },

  compare(a, b) {
    if (a.value < b.value) return -1;
    if (a.value > b.value) return 1;
    return 0;
  },

  equals(a, b) {
    return a.value === b.value;
  },

  isZero(value) {
    return value.value === 0;
  },

  isInteger(value) {
    return Number.isInteger(value.value);
  },
} satisfies NumericBackend);

function getBackend(value: NumericValue): NumericBackend {
  switch (value.kind) {
    case "number":
      return numberBackend;
  }
}

export function isNumericValue(value: unknown): value is NumericValue {
  return (
    typeof value === "object"
    && value !== null
    && "kind" in value
    && (value as { kind?: string }).kind === "number"
    && typeof (value as { value?: unknown }).value === "number"
  );
}

export function numericToApproxNumber(value: NumericValue): number {
  return getBackend(value).toApproxNumber(value);
}

export function numericToCanonicalString(value: NumericValue): string {
  return getBackend(value).toCanonicalString(value);
}

export function numericEquals(a: NumericValue, b: NumericValue): boolean {
  if (a.kind !== b.kind) return false;
  return getBackend(a).equals(a, b);
}

export function formatNumericForDisplay(
  value: NumericValue,
  pattern?: string,
  settings: NumericSeparatorSettings = {},
): string {
  const backend = getBackend(value);
  const format = pattern?.trim() ? getDisplayNumberFormat(pattern) : null;
  const { decimalSeparator, thousandsSeparator } = resolveNumericSeparators(settings);
  if (!format) {
    const canonical = numericToCanonicalString(value);
    const [mantissa, exponent] = canonical.split(/e/i);
    const localizedMantissa = mantissa.replace(".", decimalSeparator);
    return exponent ? `${localizedMantissa}e${exponent}` : localizedMantissa;
  }

  const raw = backend.toApproxNumber(value);
  const sign = raw < 0 ? "-" : "";
  if (format.kind === "scientific") {
    const [sourceMantissa, sourceExponent = "0"] = Math.abs(raw).toExponential().split("e");
    const decimalExponent = raw === 0 ? 0 : Number(sourceExponent);
    let exponentValue = Math.floor(decimalExponent / format.integerDigits) * format.integerDigits;
    let roundedMantissa = formatRoundedDecimal(sourceMantissa, 1 + decimalExponent - exponentValue, format.maxFractionDigits);
    if (Number(roundedMantissa) >= Math.pow(10, format.integerDigits)) {
      exponentValue += format.integerDigits;
      roundedMantissa = formatRoundedNumber(1, format.maxFractionDigits, 1);
    }
    const [rawIntegerPart, rawFractionPart = ""] = roundedMantissa.split(".");
    const integerPart = rawIntegerPart.padStart(raw === 0 ? format.integerDigits : format.minIntegerDigits, "0");
    const fractionPart = trimOptionalFractionDigits(
      rawFractionPart,
      format.minFractionDigits,
      format.maxFractionDigits,
    );
    const exponentSign = exponentValue < 0
      ? "-"
      : (format.showPositiveExponentSign ? "+" : "");
    const exponentDigits = String(Math.abs(exponentValue)).padStart(format.exponentDigits, "0");
    const mantissa = fractionPart.length > 0
      ? `${integerPart}${decimalSeparator}${fractionPart}`
      : integerPart;
    return `${sign}${format.prefix}${mantissa}E${exponentSign}${exponentDigits}${format.suffix}`;
  }

  if (format.kind === "fraction") {
    return formatFractionNumber(raw, format, thousandsSeparator);
  }

  const precision = digitWidth(format.fractionPlaceholders);
  const [rawIntegerPart, rawFractionPart = ""] = formatRoundedNumber(
    Math.abs(raw),
    precision,
    format.scale,
  ).split(".");

  const integerPart = renderIntegerPattern(rawIntegerPart, format.integerPlaceholders,
    format.useGrouping ? thousandsSeparator : "");
  const fractionPart = renderFractionPattern(rawFractionPart, format.fractionPlaceholders);

  const numberPortion = format.hasDecimalPoint
    ? `${integerPart}${decimalSeparator}${fractionPart}`
    : integerPart;
  const roundedSign = /[1-9]/.test(rawIntegerPart + rawFractionPart) ? sign : "";
  return `${roundedSign}${format.prefix}${numberPortion}${format.suffix}`;
}

export { createOwnedNumericBackend } from "./owned-numeric-backend";
