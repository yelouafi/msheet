const SECONDS_PER_DAY = 24 * 60 * 60;
const MILLISECONDS_PER_DAY = SECONDS_PER_DAY * 1000;
const SPREADSHEET_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);

const ISO_DATE_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const LOCALE_DATE_RE = /^(\d{1,4})([\/.-])(\d{1,4})\2(\d{1,4})$/;
const TIME_RE = /^(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?$/i;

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

function parseDateParts(
  text: string,
  locale: TemporalLocaleInfo,
  dateOrderPreference: DateOrderPreference,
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
  if (!localeMatch) return null;

  const [, firstText, , secondText, thirdText] = localeMatch;
  let yearText: string;
  let monthText: string;
  let dayText: string;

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

  if (yearText.length !== 2 && yearText.length !== 4) return null;

  const month = Number(monthText);
  const day = Number(dayText);
  const yearNumber = Number(yearText);
  const year = yearText.length === 2 ? normalizeTwoDigitYear(yearNumber) : yearNumber;
  return isValidDateParts(year, month, day) ? { year, month, day } : null;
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
): ParsedTemporalInput | null {
  const localeInfo = resolveTemporalLocale(locale);
  const trimmed = text.trim();
  if (trimmed === "") return null;

  const splitMatch = trimmed.match(/^(.*?)[ T]+(.*)$/);
  if (splitMatch) {
    const [, dateText, timeText] = splitMatch;
    const dateParts = parseDateParts(dateText, localeInfo, dateOrderPreference);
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

  const dateParts = parseDateParts(trimmed, localeInfo, dateOrderPreference);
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
  switch (kind) {
    case "date":
      return formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference);
    case "time":
      return formatCanonicalLocaleTime(serialNumber, localeInfo);
    case "date-time":
      return `${formatCanonicalLocaleDate(serialNumber, localeInfo, dateOrderPreference)} ${formatCanonicalLocaleTime(serialNumber, localeInfo)}`;
  }
}
