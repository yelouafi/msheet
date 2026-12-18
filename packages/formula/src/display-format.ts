import { isError } from "@msheet/core/errors";
import type { CellData, CellFormat, CellValue } from "@msheet/core/types";
import type { DeepReadonly } from "@msheet/core/readonly";
import {
  compileDisplayFormat,
  selectDisplayFormatSection,
  type CompiledDisplayFormat,
  type CompiledDisplayFormatSection,
} from "./display-format-compiler";
import { tokenizeDisplayFormat, type DisplayFormatToken } from "./display-format-parser";
import {
  type NumberValue,
  readNumberFormatScale,
  formatNumericForDisplay,
  formatRoundedNumber,
  resolveNumericSeparators,
  protectNumericFormatLiterals,
  isNumericValue,
  numberBackend,
} from "@msheet/core/numeric";
import {
  getLocalizedBooleanLiteral,
} from "./localization";
import { resolveFormulaLocale } from "./formula-locale";
import {
  formatTemporalDisplay,
  getSerialDateParts,
  getSerialWeekday,
  isSerialInDateRange,
  type DateOrderPreference,
  type TemporalInputKind,
} from "@msheet/core/temporal";

export const DEFAULT_CURRENCY_SYMBOL = "$";
export const DISPLAY_FORMAT_PLAIN_TEXT = "@";
export const DISPLAY_FORMAT_NUMBER = "#,##0.00";
export const DISPLAY_FORMAT_PERCENT = "0.00%";
export const DISPLAY_FORMAT_SCIENTIFIC = "0.00E+00";
export const DISPLAY_FORMAT_CURRENCY = "$#,##0.00";
export const DISPLAY_FORMAT_CURRENCY_ROUNDED = "$#,##0";
export const DISPLAY_FORMAT_DATE = "m/d/yy";
export const DISPLAY_FORMAT_REGIONAL_DATE_TIME = "m/d/yy h:mm";

/** Excel built-ins 14/22; only cell rendering interprets these regionally. */
export function isRegionalDateDisplayFormat(code: string | undefined): typeof DISPLAY_FORMAT_DATE | typeof DISPLAY_FORMAT_REGIONAL_DATE_TIME | undefined {
  const normalized = code?.toLowerCase();
  return normalized === DISPLAY_FORMAT_DATE || normalized === DISPLAY_FORMAT_REGIONAL_DATE_TIME ? normalized : undefined;
}
export const DISPLAY_FORMAT_TIME = "h:mm:ss AM/PM";
export const DISPLAY_FORMAT_DATE_TIME = "m/d/yyyy hh:mm:ss";
export const DISPLAY_FORMAT_DURATION = "[h]:mm:ss";
const SECONDS_PER_DAY = 24 * 60 * 60;
const MONTH_NAMES_SHORT = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const MONTH_NAMES_LONG = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const WEEKDAY_NAMES_SHORT = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const WEEKDAY_NAMES_LONG = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const DISPLAY_FORMAT_COLOR_MAP: Record<string, string> = {
  black: "#000000",
  blue: "#0000ff",
  cyan: "#00ffff",
  green: "#008000",
  magenta: "#ff00ff",
  red: "#ff0000",
  white: "#ffffff",
  yellow: "#ffff00",
};
const compiledDisplayFormatCache = new Map<string, CompiledDisplayFormat>();

export interface FormattedCellDisplay {
  text: string;
  color?: string;
  /** UTF-16 position of the sole text placeholder, absent for substituted text. */
  valueOffset?: number;
  fill?: {char: string; index: number};
}

export function getCellDisplayFormat(
  format?: CellFormat,
): string | undefined {
  return format?.displayFormat;
}

function resolveDefaultSpreadsheetLocale(): string {
  return new Intl.DateTimeFormat().resolvedOptions().locale;
}

function normalizeLocaleSetting(value: string | undefined): string {
  const normalized = (value ?? resolveDefaultSpreadsheetLocale()).replace(/[\r\n]/g, "").trim();
  return normalized || resolveDefaultSpreadsheetLocale();
}

function normalizeCurrencySetting(value: string | undefined): string {
  return (value ?? "").replace(/[\r\n]/g, "");
}

function escapeDisplayFormatLiteral(text: string): string {
  return text.replace(/"/g, '"\\""');
}

export function buildCurrencyDisplayFormat(
  currencySymbol = DEFAULT_CURRENCY_SYMBOL,
  rounded = false,
): string {
  const normalizedCurrencySymbol = normalizeCurrencySetting(currencySymbol) || DEFAULT_CURRENCY_SYMBOL;
  if (normalizedCurrencySymbol === DEFAULT_CURRENCY_SYMBOL) {
    return rounded ? DISPLAY_FORMAT_CURRENCY_ROUNDED : DISPLAY_FORMAT_CURRENCY;
  }

  const basePattern = rounded ? "#,##0" : "#,##0.00";
  return `"${escapeDisplayFormatLiteral(normalizedCurrencySymbol)}"${basePattern}`;
}

export function getCurrencyDisplayPreview(
  currencySymbol = DEFAULT_CURRENCY_SYMBOL,
  rounded = false,
): string {
  const normalizedCurrencySymbol = normalizeCurrencySetting(currencySymbol) || DEFAULT_CURRENCY_SYMBOL;
  return `${normalizedCurrencySymbol}${rounded ? "1,000" : "1,000.12"}`;
}

export function buildInferredPercentDisplayFormat(
  fractionDigits: number,
): string {
  return fractionDigits > 0 ? "0.00%" : "0%";
}

function isSimplePercentDisplayFormat(displayFormat: string | undefined): boolean {
  const trimmed = displayFormat?.trim();
  return trimmed === "0%" || /^0\.[#0?]+%$/.test(trimmed ?? "");
}

export function getDisplayFormatLabel(
  displayFormat?: string,
  currencySymbol = DEFAULT_CURRENCY_SYMBOL,
): string {
  if (isSimplePercentDisplayFormat(displayFormat)) {
    return "Percent";
  }

  const regional = isRegionalDateDisplayFormat(displayFormat);
  if (regional) return regional === DISPLAY_FORMAT_DATE ? "Date" : "Date time";

  switch (displayFormat) {
    case undefined:
      return "Automatic";
    case DISPLAY_FORMAT_PLAIN_TEXT:
      return "Plain text";
    case DISPLAY_FORMAT_NUMBER:
      return "Number";
    case DISPLAY_FORMAT_SCIENTIFIC:
      return "Scientific";
    case buildCurrencyDisplayFormat(currencySymbol):
      return "Currency";
    case buildCurrencyDisplayFormat(currencySymbol, true):
      return "Currency rounded";
    case DISPLAY_FORMAT_DATE:
      return "Date";
    case DISPLAY_FORMAT_TIME:
      return "Time";
    case DISPLAY_FORMAT_DATE_TIME:
      return "Date time";
    case DISPLAY_FORMAT_DURATION:
      return "Duration";
    default:
      return "Custom";
  }
}

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

/** Shared bounded compilation cache; consumers must treat the result as read-only. */
export function getCompiledDisplayFormat(
  displayFormat: string | undefined,
): CompiledDisplayFormat | null {
  // Only blank formats normalize; edge whitespace can be literal or escaped.
  if (!displayFormat?.trim()) return null;

  const cached = compiledDisplayFormatCache.get(displayFormat);
  if (cached) return cached;

  const compiled = compileDisplayFormat(displayFormat);
  // Bound process-wide retention across opened workbooks. Oversized custom
  // formats remain supported, but are compiled on demand without caching.
  if (displayFormat.length <= 4096) {
    if (compiledDisplayFormatCache.size >= 128) {
      compiledDisplayFormatCache.delete(compiledDisplayFormatCache.keys().next().value!);
    }
    compiledDisplayFormatCache.set(displayFormat, compiled);
  }
  return compiled;
}

function inferTemporalInputKindFromSection(
  section: CompiledDisplayFormatSection,
  options?: {readonly elapsed: "time" | "number"},
): TemporalInputKind | undefined {
  if (section.kind !== "date-time" && section.kind !== "duration") return undefined;
  if (section.kind === "duration" && options?.elapsed === "number") return undefined;

  let hasDatePart = false;
  let hasTimePart = false;
  for (const part of section.parts) {
    if (part.kind === "duration") hasTimePart = true;
    if (part.kind !== "date") continue;
    switch (part.field) {
      case "year":
      case "month":
      case "monthName":
      case "day":
      case "weekday":
        hasDatePart = true;
        break;
      case "hour":
      case "minute":
      case "second":
      case "meridiem":
        hasTimePart = true;
        break;
    }
  }

  // Elapsed/calendar mixtures have no safe temporal editor interpretation.
  if (section.kind === "duration" && hasDatePart) return undefined;
  if (hasDatePart && hasTimePart) return "date-time";
  if (hasDatePart) return "date";
  if (hasTimePart) return "time";
  return undefined;
}

export function inferTemporalInputKindFromDisplayFormat(
  displayFormat: string | undefined,
  numericValue: number,
  options?: {readonly elapsed: "time" | "number"},
): TemporalInputKind | undefined {
  const compiled = getCompiledDisplayFormat(displayFormat);
  if (!compiled) return undefined;
  const selection = selectDisplayFormatSection(compiled, numericValue);
  return selection
    ? inferTemporalInputKindFromSection(selection.section, options)
    : undefined;
}

/** Spreadsheet temporal meaning follows the effective, value-selected number
 * format. Callers resolve inherited/generated formats before using this helper.
 * Elapsed formats default to time; numeric consumers (pivots) opt out explicitly. */
export function getCellTemporalKind(
  cell: {readonly value: unknown; readonly format?: {readonly displayFormat?: string}} | undefined,
  options?: {readonly elapsed: "time" | "number"},
): TemporalInputKind | undefined {
  return isNumericValue(cell?.value)
    ? inferTemporalInputKindFromDisplayFormat(cell.format?.displayFormat, cell.value.value, options)
    : undefined;
}

/** Numeric scaling for the same value-selected section used by temporal input. */
export function inferNumberInputScaleFromDisplayFormat(
  displayFormat: string | undefined,
  numericValue: number,
): number | undefined {
  const compiled = getCompiledDisplayFormat(displayFormat);
  if (!compiled) return undefined;
  const section = selectDisplayFormatSection(compiled, numericValue)?.section;
  return section?.kind === "number" && section.numericPattern !== undefined
    ? readNumberFormatScale(section.numericPattern) : undefined;
}

function resolveCompiledDisplayFormatColor(
  color: string | undefined,
): string | undefined {
  if (!color) return undefined;
  return DISPLAY_FORMAT_COLOR_MAP[color.toLowerCase()] ?? undefined;
}

function isDigitPlaceholder(token: DisplayFormatToken): boolean {
  return token.kind === "number" && /^[0#?]$/.test(token.raw);
}

function stepSectionFractionDigits(
  section: CompiledDisplayFormatSection,
  delta: number,
): {raw: string; fractionDigits: number} | undefined {
  if (section.kind !== "number") return undefined;

  // Use raw rather than compiled numericPattern: compilation consumes fill,
  // spacing and escapes. Raw also retains whitespace before directives.
  const tokens = tokenizeDisplayFormat(section.raw);
  const digits = tokens.flatMap((token, index) => isDigitPlaceholder(token) ? [index] : []);
  if (!digits.length) return undefined;
  if (tokens.some((token, index) => token.kind === "literal" && token.raw === "/"
    && index > digits[0])) return undefined;
  const decimals = tokens.flatMap((token, index) => token.kind === "number" && token.raw === "." ? [index] : []);
  if (decimals.length > 1) return undefined;

  let start: number;
  let end: number;
  let oldLength = 0;
  if (decimals.length > 0) {
    start = decimals[0];
    end = start + 1;
    while (end < tokens.length && isDigitPlaceholder(tokens[end])) end++;
    oldLength = end - start - 1;
  } else {
    const exponent = tokens.findIndex((token, index) => token.kind === "number" && /^[Ee][+-]$/.test(token.raw)
      || token.kind === "literal" && /^[Ee]$/.test(token.raw) && tokens[index + 1] !== undefined && isDigitPlaceholder(tokens[index + 1]));
    const integerDigits = digits.filter(index => exponent === -1 || index < exponent);
    if (!integerDigits.length) return undefined;
    const first = integerDigits[0], last = integerDigits[integerDigits.length - 1];
    if (tokens.slice(first, last + 1).some(token => token.kind !== "number" || !/^[0#?,]$/.test(token.raw))) return undefined;
    // The last placeholder precedes exponent digits and trailing scaling commas.
    start = last + 1;
    end = start;
  }
  const fractionDigits = Math.max(0, oldLength + delta);
  const fraction = fractionDigits > 0 ? `.${"0".repeat(fractionDigits)}` : "";
  return {raw: tokens.slice(0, start).map(token => token.raw).join("") + fraction
    + tokens.slice(end).map(token => token.raw).join(""), fractionDigits};
}

/** undefined means an ordinary section; a returned raw string also covers an
 * ineligible zero dash, which must not fall through to numeric stepping. */
function stepAccountingZeroDash(section: CompiledDisplayFormatSection, fractionDigits: number | undefined): string | undefined {
  if (section.kind !== "number" && section.kind !== "literal") return undefined;
  const tokens = tokenizeDisplayFormat(section.raw);
  if (tokens.some(token => token.kind === "number" && token.raw !== "?")) return undefined;
  const dash = tokens.findIndex(token => token.kind === "quoted" && token.raw === '"-"'
    || token.kind === "escape" && token.raw === "\\-" || token.kind === "literal" && token.raw === "-");
  if (dash === -1) return undefined;
  if (!tokens.some(token => token.kind === "fill") || fractionDigits === undefined) return section.raw;
  const questions = tokens.flatMap((token, index) => token.kind === "number" && token.raw === "?" ? [index] : []);
  if (questions.length && questions[questions.length - 1] - questions[0] + 1 !== questions.length) return section.raw;
  return tokens.map((token, index) => (token.kind === "number" && token.raw === "?" ? "" : token.raw)
    + (index === dash ? "?".repeat(fractionDigits) : "")).join("");
}

export function stepDisplayFormatFractionDigits(
  displayFormat: string | undefined,
  delta: number,
): string {
  if (delta === 0) {
    return displayFormat ?? DISPLAY_FORMAT_NUMBER;
  }

  const normalized = displayFormat === DISPLAY_FORMAT_PLAIN_TEXT
    ? DISPLAY_FORMAT_NUMBER
    : (displayFormat ?? DISPLAY_FORMAT_NUMBER);
  const compiled = getCompiledDisplayFormat(normalized);
  if (!compiled) return normalized;
  const first = compiled.sections[0] && stepSectionFractionDigits(compiled.sections[0], delta);
  let changed = false;

  const nextSections = compiled.sections.map((section, index) => {
    const zeroDash = index === 2 && compiled.sections.length >= 3
      ? stepAccountingZeroDash(section, first?.fractionDigits) : undefined;
    const raw = zeroDash ?? (index === 0 ? first : stepSectionFractionDigits(section, delta))?.raw ?? section.raw;
    if (raw !== section.raw) changed = true;
    return raw;
  });

  return changed ? nextSections.join(";") : normalized;
}

export type DisplayFormatRenderMode = "cell" | "text";

/** Excel TEXT General chooses the form retaining most digits within 11 characters. */
function formatTextGeneral(value: number, decimalSeparator: string): string {
  if (value === 0) return "0";
  const absolute = Math.abs(value);
  const [sourceMantissa, sourceExponent] = absolute.toExponential().split("e");
  let exponent = Number(sourceExponent);
  let roundedMantissa = Number(formatRoundedNumber(Number(sourceMantissa), 14, 1));
  if (roundedMantissa >= 10) {exponent++; roundedMantissa = 1;}
  const integerDigits = Math.max(1, exponent + 1);
  const trim = (text: string) => text.includes(".") ? text.replace(/0+$/, "").replace(/\.$/, "") : text;
  const fixed = trim(formatRoundedNumber(absolute, Math.max(0, 10 - integerDigits), 1));
  const exponentWidth = Math.max(2, String(Math.abs(exponent)).length);
  let mantissa = trim(formatRoundedNumber(roundedMantissa, 7 - exponentWidth, 1));
  if (Number(mantissa) >= 10) {exponent++; mantissa = "1";}
  const scientific = `${mantissa}E${exponent < 0 ? "-" : "+"}${String(Math.abs(exponent)).padStart(2, "0")}`;
  const digits = (text: string) => text.replace(".", "").replace(/^0+|0+$/g, "").length;
  const selected = fixed.split(".")[0].length > 11 || digits(mantissa) > digits(fixed) ? scientific : fixed;
  return (value < 0 ? "-" : "") + selected.replace(".", decimalSeparator);
}

function renderLiteralSection(
  section: CompiledDisplayFormatSection,
  textValue = "",
  onFill?: (char: string, index: number) => void,
  onText?: (index: number) => void,
): string {
  let output = "";

  for (const part of section.parts) {
    switch (part.kind) {
      case "fill": onFill?.(part.char, output.length - (part.backtrack ?? 0)); break;
      case "literal":
        output += part.text;
        break;
      case "text":
        onText?.(output.length);
        output += textValue;
        break;
      case "number":
        output += part.raw;
        break;
      case "date":
        if (part.field === "meridiem") {
          output += part.style === "short" ? "A/P" : "AM/PM";
        }
        break;
      case "general":
      case "fractional-second":
        break;
      case "duration":
        output += `[${part.unit}]`;
        break;
    }
  }

  return output;
}

const localizedDateNames = new Map<string, {monthsLong: string[]; monthsShort: string[]; weekdaysLong: string[]; weekdaysShort: string[]}>();
function getLocalizedDateNames(locale: string) {
  let names = localizedDateNames.get(locale);
  if (!names) {
    const months = (month: "long" | "short") => Array.from({length: 12}, (_, i) =>
      new Intl.DateTimeFormat(locale, {month, timeZone: "UTC"}).format(new Date(`2023-${pad2(i + 1)}-01T00:00:00Z`)));
    const weekdays = (weekday: "long" | "short") => Array.from({length: 7}, (_, i) =>
      new Intl.DateTimeFormat(locale, {weekday, timeZone: "UTC"}).format(new Date(`2023-01-0${i + 1}T00:00:00Z`)));
    names = {monthsLong: months("long"), monthsShort: months("short"), weekdaysLong: weekdays("long"), weekdaysShort: weekdays("short")};
    localizedDateNames.set(locale, names);
  }
  return names;
}

function getWeekdayIndex(serialNumber: number): number {
  return getSerialWeekday(serialNumber);
}

function formatDateTimeSection(
  serialNumber: number,
  section: CompiledDisplayFormatSection,
  decimalSeparator: string,
  onFill?: (char: string, index: number) => void,
): string {
  const width = section.parts.find(part => part.kind === "fractional-second")?.width ?? 0;
  const factor = 10 ** width;
  const totalTicks = Math.round(serialNumber * SECONDS_PER_DAY * factor);
  const wholeSerial = Math.floor(totalTicks / factor) / SECONDS_PER_DAY;
  const dateParts = getSerialDateParts(wholeSerial);
  const weekdayIndex = getWeekdayIndex(wholeSerial);
  const names = section.dateNameLocale ? getLocalizedDateNames(section.dateNameLocale) : undefined;
  const useHour12 = section.parts.some((part) => part.kind === "date" && part.field === "meridiem");
  let output = "";

  for (const part of section.parts) {
    switch (part.kind) {
      case "fill": onFill?.(part.char, output.length - (part.backtrack ?? 0)); break;
      case "literal":
        output += part.text;
        break;
      case "date":
        switch (part.field) {
          case "year":
            if ((part.width ?? 0) <= 1) {
              output += String(dateParts.year % 100);
            } else if ((part.width ?? 0) === 2) {
              output += pad2(dateParts.year % 100);
            } else {
              output += String(dateParts.year);
            }
            break;
          case "month":
            output += (part.width ?? 1) >= 2 ? pad2(dateParts.month) : String(dateParts.month);
            break;
          case "monthName":
            output += part.width === 5 ? (names?.monthsLong ?? MONTH_NAMES_LONG)[dateParts.month - 1]?.slice(0, 1)
              : part.style === "long"
                ? (names?.monthsLong ?? MONTH_NAMES_LONG)[dateParts.month - 1]
                : (names?.monthsShort ?? MONTH_NAMES_SHORT)[dateParts.month - 1];
            break;
          case "day":
            output += (part.width ?? 1) >= 2 ? pad2(dateParts.day) : String(dateParts.day);
            break;
          case "weekday":
            output += part.style === "long"
              ? (names?.weekdaysLong ?? WEEKDAY_NAMES_LONG)[weekdayIndex]
              : (names?.weekdaysShort ?? WEEKDAY_NAMES_SHORT)[weekdayIndex];
            break;
          case "hour": {
            const hourValue = useHour12 ? (dateParts.hours24 % 12 || 12) : dateParts.hours24;
            output += (part.width ?? 1) >= 2 ? pad2(hourValue) : String(hourValue);
            break;
          }
          case "minute":
            output += (part.width ?? 1) >= 2 ? pad2(dateParts.minutes) : String(dateParts.minutes);
            break;
          case "second":
            output += (part.width ?? 1) >= 2 ? pad2(dateParts.seconds) : String(dateParts.seconds);
            break;
          case "meridiem":
            if (part.style === "short") {
              output += dateParts.hours24 >= 12 ? "P" : "A";
            } else {
              output += dateParts.hours24 >= 12 ? "PM" : "AM";
            }
            break;
        }
        break;
      case "fractional-second":
        output += decimalSeparator + String(((totalTicks % factor) + factor) % factor).padStart(part.width, "0");
        break;
      case "general": break;
      case "number":
        output += part.raw;
        break;
      case "text":
        output += "@";
        break;
      case "duration":
        output += `[${part.unit}]`;
        break;
    }
  }

  return output;
}

function formatDurationSection(
  serialNumber: number,
  section: CompiledDisplayFormatSection,
  decimalSeparator: string,
  onFill?: (char: string, index: number) => void,
): string {
  const sign = serialNumber < 0 ? "-" : "";
  const width = section.parts.find(part => part.kind === "fractional-second")?.width ?? 0;
  const factor = 10 ** width;
  const totalTicks = Math.round(Math.abs(serialNumber) * SECONDS_PER_DAY * factor);
  const totalSeconds = Math.floor(totalTicks / factor);
  const totalMinutes = Math.floor(totalSeconds / 60);
  const totalHours = Math.floor(totalMinutes / 60);
  const secondsRemainder = totalSeconds % 60;
  const minutesRemainder = totalMinutes % 60;
  const hoursRemainder = totalHours % 24;
  let output = "";

  for (const part of section.parts) {
    switch (part.kind) {
      case "fill": onFill?.(part.char, sign.length + output.length - (part.backtrack ?? 0)); break;
      case "literal":
        output += part.text;
        break;
      case "duration":
        output += (part.unit === "h"
          ? String(totalHours)
          : part.unit === "m"
            ? String(totalMinutes)
            : String(totalSeconds)).padStart(part.width, "0");
        break;
      case "date":
        switch (part.field) {
          case "hour":
            output += (part.width ?? 1) >= 2 ? pad2(hoursRemainder) : String(hoursRemainder);
            break;
          case "minute":
            output += (part.width ?? 1) >= 2 ? pad2(minutesRemainder) : String(minutesRemainder);
            break;
          case "second":
            output += (part.width ?? 1) >= 2 ? pad2(secondsRemainder) : String(secondsRemainder);
            break;
          default:
            break;
        }
        break;
      case "fractional-second":
        output += decimalSeparator + String(totalTicks % factor).padStart(part.width, "0");
        break;
      case "general": break;
      case "number":
        output += part.raw;
        break;
      case "text":
        output += "@";
        break;
    }
  }

  return `${sign}${output}`;
}

function createFormattedCellDisplay(
  text: string,
  color?: string,
  fill?: FormattedCellDisplay["fill"],
): FormattedCellDisplay {
  return {text, ...(color ? {color} : {}), ...(fill ? {fill} : {})};
}

interface NumericFillTemplate {marker: string; pattern: string}
const numericFillTemplates = new WeakMap<CompiledDisplayFormatSection, Map<string, NumericFillTemplate>>();

/** @internal Cached by compiled section and resolved separators; never reinterpret directives. */
export function getNumericFillTemplate(section: CompiledDisplayFormatSection,
  decimalSeparator: string, thousandsSeparator: string): NumericFillTemplate | undefined {
  if (!section.numericFillPattern) return undefined;
  let cache = numericFillTemplates.get(section);
  if (!cache) {cache = new Map(); numericFillTemplates.set(section, cache);}
  const key = JSON.stringify([decimalSeparator, thousandsSeparator]);
  const cached = cache.get(key);
  if (cached) return cached;
  const literals = protectNumericFormatLiterals(section.numericPattern!);
  const patternText = literals.restore(literals.pattern, true);
  let marker = "\u0000";
  // The terminator differs from the initial code unit, preventing overlapping
  // occurrences when a literal ends with a prefix of the chosen marker.
  while (patternText.includes(marker) || decimalSeparator.includes(marker) || thousandsSeparator.includes(marker)) marker += "\u0001";
  const template = {marker, pattern: section.numericFillPattern.before + `"${marker}"` + section.numericFillPattern.after};
  cache.set(key, template);
  return template;
}

/** Locate fill without ever changing the unmarked numeric result. Some numeric
 * grammars reject internal literals; only a verified second pass may add metadata. */
function formatNumberSectionDisplay(value: NumberValue, section: CompiledDisplayFormatSection,
  options: {locale?: string; decimalSeparator: string; thousandsSeparator: string}, color?: string): FormattedCellDisplay {
  const text = formatNumericForDisplay(value, section.numericPattern, options);
  const fillPart = section.parts.find(part => part.kind === "fill");
  if (!fillPart) return createFormattedCellDisplay(text, color);
  const separators = resolveNumericSeparators(options);
  const template = getNumericFillTemplate(section, separators.decimalSeparator, separators.thousandsSeparator)!;
  const {marker, pattern} = template;
  const marked = formatNumericForDisplay(value, pattern, options);
  const index = marked.indexOf(marker);
  const fill = index >= 0 && marked.indexOf(marker, index + 1) === -1
    && marked.slice(0, index) + marked.slice(index + marker.length) === text
    ? {char: fillPart.char, index} : undefined;
  return createFormattedCellDisplay(text, color, fill);
}

function formatCellScalarDisplay(
  value: CellValue,
  format?: CellFormat,
  locale?: string,
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
  renderMode: DisplayFormatRenderMode = "cell",
  dateOrderPreference: DateOrderPreference = "browser",
): FormattedCellDisplay {
  if (value === null || value === undefined) return createFormattedCellDisplay("");
  if (isError(value)) return createFormattedCellDisplay(value.toString());
  if (typeof value === "boolean") {
    return createFormattedCellDisplay(
      getLocalizedBooleanLiteral(
        value,
        resolveFormulaLocale({
          locale: normalizeLocaleSetting(locale),
          functionLanguage,
        }),
      ),
    );
  }

  const displayFormat = getCellDisplayFormat(format);
  const compiledDisplayFormat = getCompiledDisplayFormat(displayFormat);

  if (isNumericValue(value)) {
    if (compiledDisplayFormat) {
      const selection = selectDisplayFormatSection(compiledDisplayFormat, value.value);
      if (selection && !selection.section.invalid) {
        const color = resolveCompiledDisplayFormatColor(selection.section.color);
        let fill: FormattedCellDisplay["fill"];
        const onFill = (char: string, index: number) => {fill = {char, index};};
        const outputDecimal = resolveNumericSeparators({locale, decimalSeparator, thousandsSeparator}).decimalSeparator;
        switch (selection.section.kind) {
          case "date-time": {
            const regional = isRegionalDateDisplayFormat(displayFormat);
            if (renderMode === "cell" && regional) {
              // Share second rounding across date and time, including midnight carry.
              // With no locale, temporal display uses the host Intl locale.
              const serial = Math.round(value.value * SECONDS_PER_DAY) / SECONDS_PER_DAY;
              const {hours24, minutes} = getSerialDateParts(serial);
              // Outside JS Date's range, retain the literal formatter's output.
              if (isSerialInDateRange(serial)) {
                const date = formatTemporalDisplay(serial, "date", locale, dateOrderPreference);
                return createFormattedCellDisplay(regional === DISPLAY_FORMAT_DATE
                  ? date : `${date} ${hours24}:${pad2(minutes)}`, color);
              }
            }
            return createFormattedCellDisplay(
              formatDateTimeSection(value.value, selection.section, outputDecimal, onFill),
              color, fill,
            );
          }
          case "duration":
            return createFormattedCellDisplay(
              formatDurationSection(value.value, selection.section, outputDecimal, onFill),
              color, fill,
            );
          case "general": {
            const raw = selection.suppressNumericSign ? Math.abs(value.value) : value.value;
            const text = renderMode === "text" ? formatTextGeneral(raw, outputDecimal)
              : formatNumericForDisplay(numberBackend.fromNumber(raw), undefined, {locale, decimalSeparator, thousandsSeparator});
            let output = "";
            for (const part of selection.section.parts) {
              if (part.kind === "fill") onFill(part.char, output.length);
              else {
                // F10 applies only when nothing but fill precedes General.
                if (part.kind === "general" && output === "" && raw < 0 && fill?.index === 0 && text.startsWith("-")) {
                  fill = {...fill, index: 1};
                }
                output += part.kind === "general" ? text : part.kind === "literal" ? part.text
                  : part.kind === "number" ? part.raw : "";
              }
            }
            return createFormattedCellDisplay(output, color, fill);
          }
          case "literal":
            return createFormattedCellDisplay(
              renderLiteralSection(selection.section, "", onFill),
              color, fill,
            );
          case "number":
            return formatNumberSectionDisplay(selection.suppressNumericSign
              ? numberBackend.fromNumber(Math.abs(value.value)) : value, selection.section,
              {locale, decimalSeparator, thousandsSeparator}, color);
          case "text":
            return createFormattedCellDisplay(formatNumericForDisplay(value, undefined, {locale, decimalSeparator, thousandsSeparator}));
        }
      }
    }

    return createFormattedCellDisplay(formatNumericForDisplay(value, compiledDisplayFormat ? undefined : displayFormat, {
      locale,
      decimalSeparator,
      thousandsSeparator,
    }));
  }

  if (typeof value === "string" && compiledDisplayFormat) {
    const selection = selectDisplayFormatSection(compiledDisplayFormat, value);
    if (selection && (selection.section.kind === "text" || selection.section.kind === "literal")) {
      let fill: FormattedCellDisplay["fill"];
      const offsets: number[] = [];
      const text = renderLiteralSection(selection.section, value, (char, index) => {fill = {char, index};}, index => offsets.push(index));
      return {...createFormattedCellDisplay(text, resolveCompiledDisplayFormatColor(selection.section.color), fill),
        ...(!fill && offsets.length === 1 ? {valueOffset: offsets[0]} : {})};
    }
  }

  return {...createFormattedCellDisplay(String(value)), ...(typeof value === "string" ? {valueOffset: 0} : {})};
}

export function formatCellScalarValue(
  value: CellValue,
  format?: CellFormat,
  locale?: string,
  decimalSeparator = "",
  thousandsSeparator = "",
  renderMode: DisplayFormatRenderMode = "cell",
  dateOrderPreference: DateOrderPreference = "browser",
): string {
  return formatCellScalarDisplay(
    value,
    format,
    locale,
    decimalSeparator,
    thousandsSeparator,
    undefined,
    renderMode,
    dateOrderPreference,
  ).text;
}

export function formatCellDisplay(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): FormattedCellDisplay {
  if (!cell) return createFormattedCellDisplay("");
  return formatCellScalarDisplay(
    cell.value,
    cell.format,
    locale,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
    "cell",
    dateOrderPreference,
  );
}

export function getCellDisplayTextColor(
  cell: DeepReadonly<CellData> | undefined,
): string | undefined {
  return formatCellDisplay(cell).color;
}

export function formatCellDisplayValue(
  cell: DeepReadonly<CellData> | undefined,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  thousandsSeparator = "",
  functionLanguage?: string,
): string {
  return formatCellDisplay(
    cell,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  ).text;
}
