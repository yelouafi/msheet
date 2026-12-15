import {resolveNumericSeparators} from "./numeric";

const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;
const SPREADSHEET_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);

const ISO_DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const LOCALE_DATE_RE = /^(\d{1,4})([\/.-])(\d{1,4})\2(\d{1,4})$/;
const inputTimeGrammarCache = new Map<string, RegExp>();
function inputTimeGrammar(decimalSeparator: string): RegExp {
  let grammar = inputTimeGrammarCache.get(decimalSeparator);
  if (!grammar) {
    const decimal = decimalSeparator.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    grammar = new RegExp(`^(\\d{1,4}):(\\d{1,3})(?::(\\d{1,3}))?(?:${decimal}(\\d*))?(?:\\s*(AM|PM))?$`, "i");
    inputTimeGrammarCache.set(decimalSeparator, grammar);
  }
  return grammar;
}

// Month-name date patterns: e.g. "22-MAY-2011", "22-Aug-2011", "5-JUL", "JUL-5-2011"
// Accepts day-MonthName-year or day-MonthName (omitted year) or MonthName-day-year
const MONTH_NAME_DATE_RE = /^(\d{1,2})[- ]([A-Za-z]{3,9})[- ](\d{2,4})$|^(\d{1,2})[- ]([A-Za-z]{3,9})$|^([A-Za-z]{3,9})[- ](\d{1,2})[- ](\d{2,4})$/;
const DATE_TIME_SPLIT_RE = /^(.*?)[ T]+(.*)$/;
const BIDI_CONTROL_RE = /[\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g;

const MONTH_NAME_MAP: Record<string, number> = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
  january: 1, february: 2, march: 3, april: 4, june: 6,
  july: 7, august: 8, september: 9, october: 10, november: 11, december: 12,
};

export type DateOrder = "mdy" | "dmy" | "ymd";
export type DateOrderPreference = "browser" | DateOrder;
export type TemporalInputKind = "date" | "time" | "date-time";

export interface TemporalLocaleInfo {
  locale: string;
  dateOrder: DateOrder;
  dateSeparator: string;
  hour12: boolean;
}

export type TemporalInputShape =
  | {kind: "date-numeric"}
  | {kind: "date-month-name"}
  | {kind: "date-month-year"}
  | {kind: "date-time"}
  | {kind: "general"}
  | {kind: "time"; seconds: boolean; ampm: boolean; duration?: true; fraction?: true};

export interface ParsedTemporalInput {
  kind: TemporalInputKind;
  serialNumber: number;
  /** Entry grammar only; formula coercion does not infer cell formats. */
  shape?: TemporalInputShape;
}

const temporalLocaleCache = new Map<string, TemporalLocaleInfo>();
const temporalDisplayFormatterCache = new Map<string, Intl.DateTimeFormat>();

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

function normalizeTwoDigitYear(year: number): number {
  return year >= 30 ? 1900 + year : 2000 + year;
}

function isValidDateParts(year: number, month: number, day: number): boolean {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return false;
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;

  if (year === 1900 && month === 2 && day === 29) return true;
  const date = new Date(civilUtcMilliseconds(year, month, day));
  return (
    date.getUTCFullYear() === year &&
    date.getUTCMonth() === month - 1 &&
    date.getUTCDate() === day
  );
}

function parseMonthName(text: string): number | null {
  return MONTH_NAME_MAP[text.toLowerCase()] ?? null;
}

function parseMonthNameDateParts(
  text: string,
  nowYear?: number,
): { year: number; month: number; day: number } | null {
  const m = text.replace(/,\s*/, " ").match(MONTH_NAME_DATE_RE);
  if (!m) return null;

  let day: number;
  let month: number;
  let year: number;

  if (m[1] !== undefined && m[2] !== undefined && m[3] !== undefined) {
    // day-MonthName-year: "22-MAY-2011"
    day = Number(m[1]);
    const parsedMonth = parseMonthName(m[2]);
    if (parsedMonth === null) return null;
    month = parsedMonth;
    const yearNum = Number(m[3]);
    year = m[3].length === 2 ? normalizeTwoDigitYear(yearNum) : yearNum;
  } else if (m[4] !== undefined && m[5] !== undefined) {
    // day-MonthName (omitted year): "5-JUL"
    day = Number(m[4]);
    const parsedMonth = parseMonthName(m[5]);
    if (parsedMonth === null) return null;
    month = parsedMonth;
    if (nowYear === undefined) return null;
    year = nowYear;
  } else if (m[6] !== undefined && m[7] !== undefined && m[8] !== undefined) {
    // MonthName-day-year: "JUL-5-2011"
    const parsedMonth = parseMonthName(m[6]);
    if (parsedMonth === null) return null;
    month = parsedMonth;
    day = Number(m[7]);
    const yearNum = Number(m[8]);
    year = m[8].length === 2 ? normalizeTwoDigitYear(yearNum) : yearNum;
  } else {
    return null;
  }

  return isValidDateParts(year, month, day) ? { year, month, day } : null;
}

function parseDateParts(
  text: string,
  locale: TemporalLocaleInfo,
  dateOrderPreference: DateOrderPreference,
  nowYear?: number,
): { year: number; month: number; day: number } | null {
  const isoMatch = text.match(ISO_DATE_RE);
  if (isoMatch) {
    const [, yearText, monthText, dayText] = isoMatch;
    const year = Number(yearText);
    const month = Number(monthText);
    const day = Number(dayText);
    return isValidDateParts(year, month, day) ? { year, month, day } : null;
  }

  const localeMatch = text.match(LOCALE_DATE_RE);
  if (localeMatch) {
    const [, firstText, , secondText, thirdText] = localeMatch;
    let yearText: string;
    let monthText: string;
    let dayText: string;

    // If the first component has 4 digits it must be the year (YYYY/MM/DD or YYYY-MM-DD)
    // regardless of locale date order preference.
    const firstIsYear = firstText.length === 4 && Number(firstText) > 31;
    if (firstIsYear) {
      yearText = firstText;
      monthText = secondText;
      dayText = thirdText;
    } else {
      const dateOrder = dateOrderPreference === "browser"
        ? locale.dateOrder
        : dateOrderPreference;

      switch (dateOrder) {
        case "dmy":
          dayText = firstText;
          monthText = secondText;
          yearText = thirdText;
          break;
        case "ymd":
          yearText = firstText;
          monthText = secondText;
          dayText = thirdText;
          break;
        case "mdy":
        default:
          monthText = firstText;
          dayText = secondText;
          yearText = thirdText;
          break;
      }
    }

    if (yearText.length !== 2 && yearText.length !== 4) return null;

    const month = Number(monthText);
    const day = Number(dayText);
    const yearNumber = Number(yearText);
    const year = yearText.length === 2 ? normalizeTwoDigitYear(yearNumber) : yearNumber;
    if (isValidDateParts(year, month, day)) return { year, month, day };
  }

  // Try month-name formats: "22-MAY-2011", "22-Aug-2011", "5-JUL", "JUL-5-2011"
  const monthYear = text.match(/^([A-Za-z]{3,9})[ -](\d{4})$/);
  if (monthYear) {
    const month = parseMonthName(monthYear[1]);
    const year = Number(monthYear[2]);
    if (month !== null && isValidDateParts(year, month, 1)) return {year, month, day: 1};
  }
  return parseMonthNameDateParts(text, nowYear);
}

function parseTimeParts(
  text: string,
  grammar: RegExp,
): {serialNumber: number; shape: TemporalInputShape} | null {
  const match = text.match(grammar);
  if (!match) return null;
  const [, first, second, third, fractionText, meridiem] = match;
  const fraction = fractionText !== undefined && fractionText !== "";
  const minuteSecondForm = fraction && third === undefined;
  if (minuteSecondForm ? first.length > 3 : first.length > 2 && first[0] === "0") return null;
  const hours = minuteSecondForm ? 0 : Number(first);
  const minutes = Number(minuteSecondForm ? first : second);
  const seconds = Number(minuteSecondForm ? second : third ?? "0");
  const overflow = minutes >= 60 || seconds >= 60;
  if (meridiem && (Number(first) < 1 || Number(first) > 12 || overflow)) return null;
  // Fractional two-field forms are minutes:seconds, including with AM/PM.
  // Extended hours may not combine with overflowing minute/second fields.
  if (!minuteSecondForm && hours >= 24 && overflow) return null;
  const hours24 = meridiem
    ? minuteSecondForm ? (meridiem.toUpperCase() === "PM" ? 12 : 0)
      : hours % 12 + (meridiem.toUpperCase() === "PM" ? 12 : 0)
    : hours;
  // Excel rounds half up to milliseconds, including carry into the next second.
  const milliseconds = Number((fractionText ?? "").slice(0, 3).padEnd(3, "0"))
    + (Number(fractionText?.[3] ?? "0") >= 5 ? 1 : 0);
  const totalSeconds = hours24 * 3600 + minutes * 60 + seconds + milliseconds / 1000;
  if (totalSeconds >= 36_000_000) return null;
  return {
    serialNumber: totalSeconds / SECONDS_PER_DAY,
    shape: fraction
      ? {kind: "time", seconds: true, ampm: !!meridiem, ...(hours >= 24 ? {duration: true} : {}), fraction: true}
      : overflow ? {kind: "general"}
      : {kind: "time", seconds: third !== undefined, ampm: !!meridiem, ...(hours >= 24 ? {duration: true} : {})},
  };
}

function isPotentialDateInput(text: string): boolean {
  return ISO_DATE_RE.test(text) ||
    LOCALE_DATE_RE.test(text) ||
    MONTH_NAME_DATE_RE.test(text.replace(/,\s*/, " ")) || /^[A-Za-z]{3,9}[ -]\d{4}$/.test(text);
}

function isPotentialTemporalInput(text: string, options: TemporalParsingOptions | undefined, timeGrammar: RegExp): boolean {
  if (options?.grammar === "formula") return isPotentialFormulaTemporal(text, options);
  // All accepted formats are short and tightly structured. Rejecting ordinary
  // prose here avoids running locale/date parsing for every text cell in a
  // large paste or import.
  if (text === "" || text.length > 64) return false;
  if (isPotentialDateInput(text) || timeGrammar.test(text)) return true;

  const splitMatch = text.match(DATE_TIME_SPLIT_RE);
  return splitMatch !== null &&
    isPotentialDateInput(splitMatch[1]) &&
    timeGrammar.test(splitMatch[2]);
}

export type TemporalParsingOptions =
  | { grammar: "input"; now?: Date; decimalSeparator?: string }
  | { grammar: "formula"; clock: EvaluationClock; decimalSeparator: string };

type FormulaTemporalOptions = Extract<TemporalParsingOptions, {grammar: "formula"}>;
const FORMULA_NUMERIC_DATE_RE = /^(\d{1,4})([^0-9A-Za-z]+)(\d{1,4})(?:\2(\d{1,4}))?$/;
const FORMULA_DAY_MONTH_RE = /^(\d{1,2})[- ]([A-Za-z]{3,9})(?:[- ](\d{1,4}))?$/;
const FORMULA_MONTH_FIRST_RE = /^([A-Za-z]{3,9})[- ](\d{1,4})(?:[- ](\d{1,4}))?$/;
const FORMULA_DATE_TIME_LINE_BREAK_RE = /[\r\n\u2028\u2029]/;
// Find the time by its first colon, so month-name dates can contain spaces.
// Scanning back over the hour digits is linear even for padded invalid text;
// overlapping date/separator regex quantifiers would backtrack quadratically.
function splitFormulaDateTime(text: string): {dateText: string; timeText: string} | null {
  const colon = text.indexOf(":");
  if (colon < 0 || FORMULA_DATE_TIME_LINE_BREAK_RE.test(text)) return null;
  let timeStart = colon;
  while (timeStart > 0 && text[timeStart - 1] >= "0" && text[timeStart - 1] <= "9") timeStart--;
  if (timeStart === colon || timeStart === 0) return null;
  // Formula date-times require one or more spaces, never T. Consume the
  // complete separator run in one backward scan to keep the split linear.
  let dateEnd = timeStart;
  while (dateEnd > 0 && text[dateEnd - 1] === " ") dateEnd--;
  if (dateEnd === timeStart) return null;
  return {dateText: text.slice(0, dateEnd), timeText: text.slice(timeStart)};
}
const formulaTimeGrammarCache = new Map<string, RegExp>();

function formulaTimeGrammar(decimalSeparator: string): RegExp {
  let grammar = formulaTimeGrammarCache.get(decimalSeparator);
  if (!grammar) {
    const decimal = decimalSeparator.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    grammar = new RegExp(`^(\\d+):(\\d{2})(?::(\\d{2}))?(?:${decimal}(\\d+))?(?:\\s*(AM|PM))?$`, "i");
    formulaTimeGrammarCache.set(decimalSeparator, grammar);
  }
  return grammar;
}

function isPotentialFormulaDate(text: string): boolean {
  return FORMULA_NUMERIC_DATE_RE.test(text) || FORMULA_DAY_MONTH_RE.test(text)
    || FORMULA_MONTH_FIRST_RE.test(text);
}

function isPotentialFormulaTemporal(text: string, options: FormulaTemporalOptions): boolean {
  if (text === "") return false;
  const timeGrammar = formulaTimeGrammar(options.decimalSeparator);
  if (isPotentialFormulaDate(text) || timeGrammar.test(text)) return true;
  const split = splitFormulaDateTime(text);
  return split !== null && isPotentialFormulaDate(split.dateText) && timeGrammar.test(split.timeText);
}

function parseFormulaYear(text: string): number | null {
  if (text.length !== 1 && text.length !== 2 && text.length !== 4) return null;
  return text.length <= 2 ? normalizeTwoDigitYear(Number(text)) : Number(text);
}

function parseFormulaDateParts(text: string, locale: TemporalLocaleInfo,
  preference: DateOrderPreference, clock: EvaluationClock): {year: number; month: number; day: number} | null {
  const order = preference === "browser" ? locale.dateOrder : preference;
  const valid = (year: number | null, month: number, day: number) =>
    year !== null && isValidDateParts(year, month, day) ? {year, month, day} : null;
  const numeric = text.match(FORMULA_NUMERIC_DATE_RE);
  if (numeric) {
    const [, a, separator, b, c] = numeric;
    if (separator !== "/" && separator !== "-" && separator !== locale.dateSeparator) return null;
    if (c === undefined) {
      // Excel tries calendar-valid d/m (m/d in mdy, inferred for ymd) in the
      // captured local year first. Only then try m/y; 00 and 0000 are rejected.
      const partial = order === "dmy" ? valid(localDateTimeParts(clock).year, Number(b), Number(a))
        : valid(localDateTimeParts(clock).year, Number(a), Number(b));
      if (partial) return partial;
      if ((b.length !== 2 && b.length !== 4) || Number(b) === 0) return null;
      return valid(parseFormulaYear(b), Number(a), 1);
    }
    if (a.length === 4 && Number(a) > 31) return valid(parseFormulaYear(a), Number(b), Number(c));
    if (order === "ymd") return valid(parseFormulaYear(a), Number(b), Number(c));
    return order === "dmy" ? valid(parseFormulaYear(c), Number(b), Number(a))
      : valid(parseFormulaYear(c), Number(a), Number(b));
  }
  const dayFirst = text.match(FORMULA_DAY_MONTH_RE);
  if (dayFirst) {
    const month = parseMonthName(dayFirst[2]);
    return month === null ? null : valid(dayFirst[3] === undefined ? localDateTimeParts(clock).year
      : parseFormulaYear(dayFirst[3]), month, Number(dayFirst[1]));
  }
  const monthFirst = text.match(FORMULA_MONTH_FIRST_RE);
  if (!monthFirst) return null;
  const [, name, n, year] = monthFirst;
  const month = parseMonthName(name);
  if (month === null) return null;
  if (year !== undefined) return valid(parseFormulaYear(year), month, Number(n));
  // In dmy, Mon-n is month/year, including 0/00 -> 2000. The mdy day-first
  // interpretation when calendar-valid is inferred, unprobed.
  if (order === "mdy") {
    const day = valid(localDateTimeParts(clock).year, month, Number(n));
    if (day) return day;
  }
  return valid(parseFormulaYear(n), month, 1);
}

function parseFormulaTime(text: string, options: FormulaTemporalOptions): number | null {
  const match = text.match(formulaTimeGrammar(options.decimalSeparator));
  if (!match) return null;
  const [, first, second, third, fraction, meridiem] = match;
  let hours = Number(first);
  let minutes = Number(second);
  let seconds = Number(third ?? 0);
  // A fraction on a two-part time means mm:ss,f, not hh:mm,f.
  if (fraction !== undefined && third === undefined) {
    seconds = minutes;
    minutes = hours;
    hours = 0;
  }
  if (fraction !== undefined) seconds += Number(`0.${fraction}`);
  // Excel permits 60 in either field (carrying overflow) and any hour count.
  if (minutes > 60 || Math.floor(seconds) > 60) return null;
  if (meridiem) {
    if (Number(first) < 1 || Number(first) > 12) return null;
    hours = hours % 12 + (meridiem.toUpperCase() === "PM" ? 12 : 0);
  }
  const serial = timePartsToSerial(hours, minutes, seconds);
  return Number.isFinite(serial) ? serial : null;
}

function parseFormulaTemporal(text: string, locale: TemporalLocaleInfo,
  preference: DateOrderPreference, options: FormulaTemporalOptions): ParsedTemporalInput | null {
  const split = splitFormulaDateTime(text);
  if (split) {
    const date = parseFormulaDateParts(split.dateText, locale, preference, options.clock);
    const time = parseFormulaTime(split.timeText, options);
    if (date && time !== null) return {kind: "date-time",
      serialNumber: datePartsToSerial(date.year, date.month, date.day) + time};
  }
  const date = parseFormulaDateParts(text, locale, preference, options.clock);
  if (date) return {kind: "date", serialNumber: datePartsToSerial(date.year, date.month, date.day)};
  const time = parseFormulaTime(text, options);
  return time === null ? null : {kind: "time", serialNumber: time};
}

function datePartsToSerial(year: number, month: number, day: number): number {
  // Normalize months before adding days: the fictitious leap day participates
  // in overflow, including March 0 and February 30.
  const normalizedYear = year + Math.floor((month - 1) / 12);
  const normalizedMonth = ((month - 1) % 12 + 12) % 12 + 1;
  const first = (civilUtcMilliseconds(normalizedYear, normalizedMonth, 1) - SPREADSHEET_EPOCH_UTC_MS) / MILLISECONDS_PER_DAY;
  return first - (normalizedYear < 1900 || normalizedYear === 1900 && normalizedMonth < 3 ? 1 : 0) + day - 1;
}

function timePartsToSerial(hours24: number, minutes: number, seconds: number): number {
  return ((hours24 * 3600) + (minutes * 60) + seconds) / SECONDS_PER_DAY;
}

/** Gregorian UTC boundary without Date.UTC's implicit year + 1900 for 0..99. */
function civilUtcMilliseconds(year: number, month: number, day: number): number {
  const date = new Date(0);
  date.setUTCFullYear(year, month - 1, day);
  return date.getTime();
}

/** Days in a real Gregorian month (February 1900 has 28). */
export function daysInMonth(year: number, month: number): number {
  return new Date(civilUtcMilliseconds(year, month + 1, 0)).getUTCDate();
}

/** Excel calendar month length, including February 1900's fictitious 29th. */
export function excelDaysInMonth(year: number, month: number): number {
  return year === 1900 && month === 2 ? 29 : daysInMonth(year, month);
}

export function buildDateSerial(year: number, month: number, day: number): number {
  return datePartsToSerial(year, month, day);
}

export function buildTimeSerial(hours24: number, minutes: number, seconds: number): number {
  return timePartsToSerial(hours24, minutes, seconds);
}

/** Captured local − UTC offset in integer minutes (east positive).
 * This is an offset at capture time, not a time zone whose DST is recomputed. */
export interface EvaluationClock {
  readonly time: number;
  readonly timeZoneOffsetMinutes: number;
}

/** The sole host-local Date boundary for evaluation clocks. */
export function captureEvaluationClock(instant: Date): EvaluationClock {
  const time = instant.getTime();
  if (!Number.isFinite(time)) throw new TypeError("Invalid workbook evaluation time.");
  return {time, timeZoneOffsetMinutes: 0 - Math.round(instant.getTimezoneOffset())};
}

export function localDateTimeParts(clock: EvaluationClock) {
  const local = new Date(clock.time + clock.timeZoneOffsetMinutes * 60_000);
  return {year: local.getUTCFullYear(), month: local.getUTCMonth() + 1, day: local.getUTCDate(),
    hours: local.getUTCHours(), minutes: local.getUTCMinutes(), seconds: local.getUTCSeconds(), ms: local.getUTCMilliseconds()};
}

/** Spreadsheet local serial at whole seconds, matching NOW's existing precision. */
export function localDateTimeSerial(clock: EvaluationClock): number {
  const {year, month, day, hours, minutes, seconds} = localDateTimeParts(clock);
  return buildDateSerial(year, month, day) + buildTimeSerial(hours, minutes, seconds);
}

function detectDatePattern(
  locale: string,
): { dateOrder: DateOrder; dateSeparator: string } {
  const formatter = new Intl.DateTimeFormat(locale, {
    year: "numeric",
    month: "numeric",
    day: "numeric",
    timeZone: "UTC",
  });
  const parts = formatter.formatToParts(new Date(Date.UTC(2006, 10, 22)));
  const order = parts
    .filter((part) =>
      part.type === "day" ||
      part.type === "month" ||
      part.type === "year"
    )
    .map((part) => part.type[0])
    .join("");
  const separator = parts.find((part) => part.type === "literal")?.value.trim() || "/";

  switch (order) {
    case "dmy":
      return { dateOrder: "dmy", dateSeparator: separator };
    case "ymd":
      return { dateOrder: "ymd", dateSeparator: separator };
    case "mdy":
    default:
      return { dateOrder: "mdy", dateSeparator: separator };
  }
}

export function resolveTemporalLocale(
  locale?: string,
): TemporalLocaleInfo {
  if (locale) {
    const direct = temporalLocaleCache.get(locale);
    if (direct) return direct;
  }

  const resolvedLocale = new Intl.DateTimeFormat(locale).resolvedOptions().locale;
  const cached = temporalLocaleCache.get(resolvedLocale);
  if (cached) return cached;

  const { dateOrder, dateSeparator } = detectDatePattern(resolvedLocale);
  const hour12 = new Intl.DateTimeFormat(resolvedLocale, {
    hour: "numeric",
    timeZone: "UTC",
  }).resolvedOptions().hour12 ?? false;

  const info: TemporalLocaleInfo = {
    locale: resolvedLocale,
    dateOrder,
    dateSeparator,
    hour12,
  };
  if (locale) {
    temporalLocaleCache.set(locale, info);
  }
  temporalLocaleCache.set(resolvedLocale, info);
  return info;
}

export function parseTemporalInput(
  text: string,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  nowOrOptions?: Date | TemporalParsingOptions,
): ParsedTemporalInput | null {
  // Intl date separators can contain invisible directionality controls (for
  // example ar-EG emits U+200F around "/"). Ignore them so formatted temporal
  // input is always accepted by this parser again.
  const trimmed = text.replace(BIDI_CONTROL_RE, "").trim();
  const options = nowOrOptions instanceof Date ? undefined : nowOrOptions;
  // Keep the prose/length fast path ahead of locale separator resolution.
  if (options?.grammar !== "formula" && (trimmed === "" || trimmed.length > 64 || !/\d/.test(trimmed)
    || !trimmed.includes(":") && !isPotentialDateInput(trimmed))) return null;
  const timeGrammar = inputTimeGrammar(options?.grammar === "formula" ? options.decimalSeparator
    : resolveNumericSeparators({locale, decimalSeparator: options?.decimalSeparator}).decimalSeparator);
  if (!isPotentialTemporalInput(trimmed, options, timeGrammar)) return null;

  const localeInfo = resolveTemporalLocale(locale);

  if (options?.grammar === "formula") {
    return parseFormulaTemporal(trimmed, localeInfo, dateOrderPreference, options);
  }
  const now = nowOrOptions instanceof Date ? nowOrOptions : options?.now;
  const nowYear = now?.getFullYear();

  const splitMatch = trimmed.match(DATE_TIME_SPLIT_RE);
  if (splitMatch) {
    const [, dateText, timeText] = splitMatch;
    const dateParts = parseDateParts(dateText, localeInfo, dateOrderPreference, nowYear);
    const timeParts = parseTimeParts(timeText, timeGrammar);
    if (dateParts && timeParts) {
      return {
        kind: "date-time",
        shape: timeParts.shape.kind === "time" && timeParts.shape.fraction ? timeParts.shape
          : timeParts.shape.kind === "general" || timeParts.shape.kind === "time" && timeParts.shape.duration
            ? {kind: "general"} : {kind: "date-time"},
        serialNumber:
          datePartsToSerial(dateParts.year, dateParts.month, dateParts.day) +
          timeParts.serialNumber,
      };
    }
  }

  const dateParts = parseDateParts(trimmed, localeInfo, dateOrderPreference, nowYear);
  if (dateParts) {
    return {
      kind: "date",
      shape: {kind: /^[A-Za-z]{3,9}[ -]\d{4}$/.test(trimmed) ? "date-month-year"
        : MONTH_NAME_DATE_RE.test(trimmed.replace(/,\s*/, " ")) ? "date-month-name" : "date-numeric"},
      serialNumber: datePartsToSerial(dateParts.year, dateParts.month, dateParts.day),
    };
  }

  const timeParts = parseTimeParts(trimmed, timeGrammar);
  if (timeParts) {
    return {
      kind: "time",
      shape: timeParts.shape,
      serialNumber: timeParts.serialNumber,
    };
  }

  return null;
}

/** Excel display/field calendar: day 0 is January 0, day 60 February 29.
 * Negative days extend continuously backwards from civil 1899-12-31. */
export function getSerialDateParts(serialNumber: number) {
  const totalSeconds = Math.round(serialNumber * SECONDS_PER_DAY);
  const dayOffset = Math.floor(totalSeconds / SECONDS_PER_DAY);
  const secondsIntoDay = totalSeconds - (dayOffset * SECONDS_PER_DAY);
  const hours24 = Math.floor(secondsIntoDay / 3600);
  const minutes = Math.floor((secondsIntoDay % 3600) / 60);
  const seconds = secondsIntoDay % 60;
  let calendarOffset = dayOffset;
  // The common post-February path needs only this one calendar comparison.
  if (dayOffset < 61) {
    if (dayOffset === 0) return {year: 1900, month: 1, day: 0, hours24, minutes, seconds};
    if (dayOffset === 60) return {year: 1900, month: 2, day: 29, hours24, minutes, seconds};
    calendarOffset += 1;
  }
  const date = new Date(SPREADSHEET_EPOCH_UTC_MS + (calendarOffset * MILLISECONDS_PER_DAY));
  return {month: date.getUTCMonth() + 1, day: date.getUTCDate(), year: date.getUTCFullYear(), hours24, minutes, seconds};
}

/** Reparsable entry calendar: day 0 spells civil 1899-12-31. */
export function getSerialEntryDateParts(serialNumber: number) {
  const parts = getSerialDateParts(serialNumber);
  return parts.day === 0 ? {...parts, year: 1899, month: 12, day: 31} : parts;
}

/** Sunday-based Excel weekday, with floor after whole-second rounding. */
export function getSerialWeekday(serialNumber: number): number {
  const d = Math.floor(Math.round(serialNumber * SECONDS_PER_DAY) / SECONDS_PER_DAY);
  return ((d + 6) % 7 + 7) % 7;
}

/** Whether the seconds-rounded serial fits the host's Gregorian Date range. */
export function isSerialInDateRange(serialNumber: number): boolean {
  const seconds = Math.round(serialNumber * SECONDS_PER_DAY);
  const d = Math.floor(seconds / SECONDS_PER_DAY);
  const milliseconds = SPREADSHEET_EPOCH_UTC_MS + seconds * 1000 + (d < 61 ? MILLISECONDS_PER_DAY : 0);
  return Number.isFinite(milliseconds) && Math.abs(milliseconds) <= 8_640_000_000_000_000;
}

export function formatDateSerial(serialNumber: number): string {
  const { month, day, year } = getSerialDateParts(serialNumber);
  return `${month}/${day}/${year}`;
}

export function formatTimeSerial(serialNumber: number): string {
  const { hours24, minutes, seconds } = getSerialDateParts(serialNumber);
  const meridiem = hours24 >= 12 ? "PM" : "AM";
  const hours12 = hours24 % 12 || 12;
  return `${hours12}:${pad2(minutes)}:${pad2(seconds)} ${meridiem}`;
}

export function formatDateTimeSerial(serialNumber: number): string {
  const { month, day, year, hours24, minutes, seconds } = getSerialDateParts(serialNumber);
  return `${month}/${day}/${year} ${hours24}:${pad2(minutes)}:${pad2(seconds)}`;
}

function getTemporalDisplayFormatter(
  locale: string,
  kind: TemporalInputKind,
): Intl.DateTimeFormat {
  const key = `${locale}:${kind}`;
  const cached = temporalDisplayFormatterCache.get(key);
  if (cached) return cached;

  const formatter = new Intl.DateTimeFormat(locale, (
    kind === "date"
      ? {
          year: "numeric",
          month: "numeric",
          day: "numeric",
          timeZone: "UTC",
        }
      : kind === "time"
        ? {
            hour: "numeric",
            minute: "2-digit",
            second: "2-digit",
            timeZone: "UTC",
          }
        : {
            year: "numeric",
            month: "numeric",
            day: "numeric",
            hour: "numeric",
            minute: "2-digit",
            second: "2-digit",
            timeZone: "UTC",
          }
  ));
  temporalDisplayFormatterCache.set(key, formatter);
  return formatter;
}

export function formatTemporalDisplay(
  serialNumber: number,
  kind: TemporalInputKind,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
): string {
  const localeInfo = resolveTemporalLocale(locale);
  if (dateOrderPreference !== "browser") {
    switch (kind) {
      case "date":
        return formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference, false);
      case "time":
        return formatCanonicalLocaleTime(serialNumber, localeInfo);
      case "date-time":
        return `${formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference, false)} ${formatCanonicalLocaleTime(serialNumber, localeInfo)}`;
    }
  }
  const {year, month, day, hours24, minutes, seconds} = getSerialDateParts(serialNumber);
  const substitute = day === 0 || year === 1900 && month === 2 && day === 29;
  const date = new Date(civilUtcMilliseconds(year, month, substitute ? Math.max(1, day - 1) : day)
    + timePartsToSerial(hours24, minutes, seconds) * MILLISECONDS_PER_DAY);
  const formatter = getTemporalDisplayFormatter(localeInfo.locale, kind);
  if (!substitute || kind === "time") return formatter.format(date);
  const leapDay = day === 29 ? formatter.formatToParts(new Date(civilUtcMilliseconds(1904, 2, 29)))
    .find(part => part.type === "day")?.value : undefined;
  return formatter.formatToParts(date).map(part => part.type !== "day" ? part.value
    : leapDay ?? new Intl.NumberFormat(localeInfo.locale, {useGrouping: false, minimumIntegerDigits: part.value.length}).format(0)).join("");
}

function formatCanonicalLocaleDate(
  serialNumber: number,
  locale: TemporalLocaleInfo,
  dateOrderPreference: DateOrderPreference,
  forInput = true,
): string {
  const { month, day, year } = forInput ? getSerialEntryDateParts(serialNumber) : getSerialDateParts(serialNumber);
  const separator = locale.dateSeparator;
  const dateOrder = dateOrderPreference === "browser"
    ? locale.dateOrder
    : dateOrderPreference;
  switch (dateOrder) {
    case "dmy":
      return `${day}${separator}${month}${separator}${year}`;
    case "ymd":
      return `${year}${separator}${pad2(month)}${separator}${pad2(day)}`;
    case "mdy":
    default:
      return `${month}${separator}${day}${separator}${year}`;
  }
}

function formatCanonicalLocaleTime(
  serialNumber: number,
  locale: TemporalLocaleInfo,
): string {
  const { hours24, minutes, seconds } = getSerialDateParts(serialNumber);
  if (!locale.hour12) {
    return `${hours24}:${pad2(minutes)}:${pad2(seconds)}`;
  }

  const meridiem = hours24 >= 12 ? "PM" : "AM";
  const hours12 = hours24 % 12 || 12;
  return `${hours12}:${pad2(minutes)}:${pad2(seconds)} ${meridiem}`;
}

export function formatTemporalInput(
  serialNumber: number,
  kind: TemporalInputKind,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
): string {
  const localeInfo = resolveTemporalLocale(locale);
  const resolvedDateOrderPreference = dateOrderPreference === "browser"
    ? localeInfo.dateOrder
    : dateOrderPreference;
  switch (kind) {
    case "date":
      return formatCanonicalLocaleDate(serialNumber, localeInfo, resolvedDateOrderPreference);
    case "time":
      return formatCanonicalLocaleTime(serialNumber, localeInfo);
    case "date-time":
      return `${formatCanonicalLocaleDate(serialNumber, localeInfo, resolvedDateOrderPreference)} ${formatCanonicalLocaleTime(serialNumber, localeInfo)}`;
  }
}

/** Reconstruct stored entry text at the entry grammar's millisecond precision.
 * Return the represented serial as well; series callers may settle floating-point
 * noise but retain arithmetic precision beyond milliseconds. Editor formatting
 * remains independent of this persistence policy. */
export function reconstructStoredTemporalInput(
  value: number,
  kind: TemporalInputKind,
  locale?: string,
  dateOrderPreference: DateOrderPreference = "browser",
  decimalSeparator = "",
  authoredInput = "",
): {input: string; serialNumber: number} {
  // Negative elapsed times have no entry-grammar spelling. Keep their numeric
  // value instead of decomposing negative remainders into invalid time fields.
  if (kind === "time" && value < 0) return {
    input: String(value).replace(".", resolveNumericSeparators({locale, decimalSeparator}).decimalSeparator), serialNumber: value,
  };
  const milliseconds = Math.round(value * MILLISECONDS_PER_DAY);
  const day = Math.floor(milliseconds / MILLISECONDS_PER_DAY);
  const timeMilliseconds = kind === "date-time" ? milliseconds - day * MILLISECONDS_PER_DAY : milliseconds;
  const fractionalMilliseconds = timeMilliseconds - Math.floor(timeMilliseconds / 1000) * 1000;
  // Keep a fractional shape even when rounding yielded zero (12:30.0001).
  const authoredFraction = /:\d+[^\d:\s]+\d+(?:\s*(?:AM|PM))?$/i.test(authoredInput);
  if (kind !== "date" && (authoredFraction || fractionalMilliseconds !== 0 || kind === "time" && milliseconds >= MILLISECONDS_PER_DAY)) {
    const hours = Math.floor(timeMilliseconds / 3_600_000);
    const minutes = pad2(Math.floor(timeMilliseconds / 60_000) % 60);
    const seconds = pad2(Math.floor(timeMilliseconds / 1000) % 60);
    const separator = resolveNumericSeparators({locale, decimalSeparator}).decimalSeparator;
    const fraction = fractionalMilliseconds === 0 ? (authoredFraction ? separator + "0" : "")
      : separator + String(fractionalMilliseconds).padStart(3, "0").replace(/0+$/, "");
    const date = kind === "date-time" ? formatTemporalInput(day, "date", locale, dateOrderPreference) + " " : "";
    return {input: `${date}${hours}:${minutes}:${seconds}${fraction}`,
      serialNumber: (kind === "date-time" ? day : 0) + timeMilliseconds / MILLISECONDS_PER_DAY};
  }
  return {input: formatTemporalInput(value, kind, locale, dateOrderPreference), serialNumber: value};
}
