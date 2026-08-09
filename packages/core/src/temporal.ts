const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;
const SPREADSHEET_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);

const ISO_DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const LOCALE_DATE_RE = /^(\d{1,4})([\/.-])(\d{1,4})\2(\d{1,4})$/;
const TIME_RE = /^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?$/i;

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

export interface ParsedTemporalInput {
  kind: TemporalInputKind;
  serialNumber: number;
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

  const date = new Date(Date.UTC(year, month - 1, day));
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
  const m = text.match(MONTH_NAME_DATE_RE);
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
  return parseMonthNameDateParts(text, nowYear);
}

function parseTimeParts(
  text: string,
): { hours24: number; minutes: number; seconds: number } | null {
  const match = text.match(TIME_RE);
  if (!match) return null;

  const [, hoursText, minutesText, secondsText = "0", meridiemText] = match;
  const minutes = Number(minutesText);
  const seconds = Number(secondsText);
  if (minutes > 59 || seconds > 59) return null;

  const hoursValue = Number(hoursText);
  if (meridiemText) {
    if (hoursValue < 1 || hoursValue > 12) return null;
    const meridiem = meridiemText.toUpperCase();
    const hours24 = meridiem === "AM"
      ? (hoursValue % 12)
      : ((hoursValue % 12) + 12);
    return { hours24, minutes, seconds };
  }

  if (hoursValue > 23) return null;
  return { hours24: hoursValue, minutes, seconds };
}

function isPotentialDateInput(text: string): boolean {
  return ISO_DATE_RE.test(text) ||
    LOCALE_DATE_RE.test(text) ||
    MONTH_NAME_DATE_RE.test(text);
}

function isPotentialTemporalInput(text: string): boolean {
  // All accepted formats are short and tightly structured. Rejecting ordinary
  // prose here avoids running locale/date parsing for every text cell in a
  // large paste or import.
  if (text === "" || text.length > 64) return false;
  if (isPotentialDateInput(text) || TIME_RE.test(text)) return true;

  const splitMatch = text.match(DATE_TIME_SPLIT_RE);
  return splitMatch !== null &&
    isPotentialDateInput(splitMatch[1]) &&
    TIME_RE.test(splitMatch[2]);
}

function datePartsToSerial(year: number, month: number, day: number): number {
  const timestamp = Date.UTC(year, month - 1, day);
  return (timestamp - SPREADSHEET_EPOCH_UTC_MS) / MILLISECONDS_PER_DAY;
}

function timePartsToSerial(hours24: number, minutes: number, seconds: number): number {
  return ((hours24 * 3600) + (minutes * 60) + seconds) / SECONDS_PER_DAY;
}

export function buildDateSerial(year: number, month: number, day: number): number {
  return datePartsToSerial(year, month, day);
}

export function buildTimeSerial(hours24: number, minutes: number, seconds: number): number {
  return timePartsToSerial(hours24, minutes, seconds);
}

export function buildDateSerialFromDate(date: Date): number {
  return buildDateSerial(
    date.getFullYear(),
    date.getMonth() + 1,
    date.getDate(),
  );
}

export function buildDateTimeSerialFromDate(date: Date): number {
  return buildDateSerialFromDate(date) + buildTimeSerial(
    date.getHours(),
    date.getMinutes(),
    date.getSeconds(),
  );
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
  now?: Date,
): ParsedTemporalInput | null {
  // Intl date separators can contain invisible directionality controls (for
  // example ar-EG emits U+200F around "/"). Ignore them so formatted temporal
  // input is always accepted by this parser again.
  const trimmed = text.replace(BIDI_CONTROL_RE, "").trim();
  if (!isPotentialTemporalInput(trimmed)) return null;

  const localeInfo = resolveTemporalLocale(locale);

  const nowYear = now?.getFullYear();

  const splitMatch = trimmed.match(DATE_TIME_SPLIT_RE);
  if (splitMatch) {
    const [, dateText, timeText] = splitMatch;
    const dateParts = parseDateParts(dateText, localeInfo, dateOrderPreference, nowYear);
    const timeParts = parseTimeParts(timeText);
    if (dateParts && timeParts) {
      return {
        kind: "date-time",
        serialNumber:
          datePartsToSerial(dateParts.year, dateParts.month, dateParts.day) +
          timePartsToSerial(timeParts.hours24, timeParts.minutes, timeParts.seconds),
      };
    }
  }

  const dateParts = parseDateParts(trimmed, localeInfo, dateOrderPreference, nowYear);
  if (dateParts) {
    return {
      kind: "date",
      serialNumber: datePartsToSerial(dateParts.year, dateParts.month, dateParts.day),
    };
  }

  const timeParts = parseTimeParts(trimmed);
  if (timeParts) {
    return {
      kind: "time",
      serialNumber: timePartsToSerial(timeParts.hours24, timeParts.minutes, timeParts.seconds),
    };
  }

  return null;
}

export function getSerialDateParts(serialNumber: number) {
  const totalSeconds = Math.round(serialNumber * SECONDS_PER_DAY);
  const dayOffset = Math.floor(totalSeconds / SECONDS_PER_DAY);
  const secondsIntoDay = totalSeconds - (dayOffset * SECONDS_PER_DAY);
  const date = new Date(SPREADSHEET_EPOCH_UTC_MS + (dayOffset * MILLISECONDS_PER_DAY));

  return {
    month: date.getUTCMonth() + 1,
    day: date.getUTCDate(),
    year: date.getUTCFullYear(),
    hours24: Math.floor(secondsIntoDay / 3600),
    minutes: Math.floor((secondsIntoDay % 3600) / 60),
    seconds: secondsIntoDay % 60,
  };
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

function getSerialDate(serialNumber: number): Date {
  const totalSeconds = Math.round(serialNumber * SECONDS_PER_DAY);
  return new Date(SPREADSHEET_EPOCH_UTC_MS + (totalSeconds * 1000));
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
  const date = getSerialDate(serialNumber);
  if (dateOrderPreference !== "browser") {
    switch (kind) {
      case "date":
        return formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference);
      case "time":
        return formatCanonicalLocaleTime(serialNumber, localeInfo);
      case "date-time":
        return `${formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference)} ${formatCanonicalLocaleTime(serialNumber, localeInfo)}`;
    }
  }
  return getTemporalDisplayFormatter(localeInfo.locale, kind).format(date);
}

function formatCanonicalLocaleDate(
  serialNumber: number,
  locale: TemporalLocaleInfo,
  dateOrderPreference: DateOrderPreference,
): string {
  const { month, day, year } = getSerialDateParts(serialNumber);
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
