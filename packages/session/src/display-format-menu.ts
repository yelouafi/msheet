import type {WorkbookDocument} from "@msheet/workbook-runtime";
import type { DeepReadonly } from "@msheet/core/readonly";
import type { CellData } from "@msheet/core/types";
import {
  buildCurrencyDisplayFormat,
  isRegionalDateDisplayFormat,
  DISPLAY_FORMAT_DATE,
  DISPLAY_FORMAT_DATE_TIME,
  DISPLAY_FORMAT_DURATION,
  DISPLAY_FORMAT_NUMBER,
  DISPLAY_FORMAT_PERCENT,
  DISPLAY_FORMAT_PLAIN_TEXT,
  DISPLAY_FORMAT_SCIENTIFIC,
  DISPLAY_FORMAT_TIME,
  stepDisplayFormatFractionDigits,
} from "@msheet/formula/display-format";
import { numberBackend, resolveNumericSeparators } from "@msheet/core/numeric";

import {resolveCurrencySymbol, resolveDefaultCurrencySymbol} from "@msheet/core/locale-settings";
import {
  buildDateSerial,
  buildTimeSerial,
  type DateOrderPreference,
  resolveTemporalLocale,
} from "@msheet/core/temporal";
import {
  resolveFormulaLocale,
  type SupportedFormulaLocale,
  type FormulaLanguageSetting,
} from "@msheet/formula/formula-locale";
import { formatCellDisplay } from "./cell-display";

export type DisplayFormatLabelKey =
  | "toolbar.displayFormat.automatic"
  | "toolbar.displayFormat.plainText"
  | "toolbar.displayFormat.number"
  | "toolbar.displayFormat.percent"
  | "toolbar.displayFormat.scientific"
  | "toolbar.displayFormat.currency"
  | "toolbar.displayFormat.currencyRounded"
  | "toolbar.displayFormat.date"
  | "toolbar.displayFormat.time"
  | "toolbar.displayFormat.dateTime"
  | "toolbar.displayFormat.duration"
  | "toolbar.displayFormat.custom"
  | "toolbar.displayFormat.customFormat";

export type DisplayFormatMenuOption = {
  id: string;
  labelKey: DisplayFormatLabelKey;
  displayFormat?: string;
  previewKind?: "number" | "percent" | "date" | "time" | "date-time" | "duration";
  kind?: "preset" | "custom";
};

/** Formatting and input preferences exposed by the current workbook contract. */
export type SpreadsheetSettings = Omit<WorkbookDocument["settings"], "workbookName">;

export interface SpreadsheetSettingsPreview {
  resolvedFunctionLanguage: SupportedFormulaLocale;
  resolvedDateOrder: string;
  resolvedSeparators: {
    decimalSeparator: string;
    thousandsSeparator: string;
  };
  defaultCurrencySymbol: string;
}

const DISPLAY_FORMAT_NUMBER_PREVIEW_CELL: CellData = {
  input: "1000.12",
  value: numberBackend.fromNumber(1000.12),
};
const DISPLAY_FORMAT_PERCENT_PREVIEW_CELL: CellData = {
  input: "0.1012",
  value: numberBackend.fromNumber(0.1012),
};
const DISPLAY_FORMAT_DATE_PREVIEW_CELL: CellData = {
  input: "2008-09-26",
  value: numberBackend.fromNumber(buildDateSerial(2008, 9, 26)),
};
const DISPLAY_FORMAT_TIME_PREVIEW_CELL: CellData = {
  input: "15:59:00",
  value: numberBackend.fromNumber(buildTimeSerial(15, 59, 0)),
};
const DISPLAY_FORMAT_DATE_TIME_PREVIEW_CELL: CellData = {
  input: "2008-09-26 15:59:00",
  value: numberBackend.fromNumber(buildDateSerial(2008, 9, 26) + buildTimeSerial(15, 59, 0)),
};
const DISPLAY_FORMAT_DURATION_PREVIEW_CELL: CellData = {
  input: "24:01:00",
  value: numberBackend.fromNumber(1 + buildTimeSerial(0, 1, 0)),
};

export const DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL: CellData = {
  input: "1234.56",
  value: numberBackend.fromNumber(1234.56),
};

export const DISPLAY_FORMAT_PERCENT_VALUE = DISPLAY_FORMAT_PERCENT;

function getDateDisplayFormat(
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): string {
  const localeInfo = resolveTemporalLocale(locale);
  const separator = localeInfo.dateSeparator || "/";
  const dateOrder = dateOrderPreference === "browser"
    ? localeInfo.dateOrder
    : dateOrderPreference;

  switch (dateOrder) {
    case "dmy":
      return `d${separator}m${separator}yyyy`;
    case "ymd":
      return `yyyy${separator}mm${separator}dd`;
    case "mdy":
    default:
      return `m${separator}d${separator}yyyy`;
  }
}

function getTimeDisplayFormat(locale: string | undefined): string {
  return resolveTemporalLocale(locale).hour12 ? DISPLAY_FORMAT_TIME : "hh:mm:ss";
}

function getDateTimeDisplayFormat(
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): string {
  return `${getDateDisplayFormat(locale, dateOrderPreference)} ${getTimeDisplayFormat(locale)}`;
}

export function getResolvedCurrencySymbol(locale: string | undefined, value: string | undefined): string {
  return resolveCurrencySymbol(locale, value);
}

export function getDefaultCurrencySymbol(locale: string | undefined): string {
  return resolveDefaultCurrencySymbol(locale);
}

export function getCurrencyDisplayFormatValue(currencySymbol: string, rounded = false): string {
  return buildCurrencyDisplayFormat(currencySymbol, rounded);
}

export function stepDisplayFormatDecimalPlaces(
  displayFormat: string | undefined,
  delta: number,
): string {
  return stepDisplayFormatFractionDigits(displayFormat, delta);
}

export function getSpreadsheetSettingsPreview(
  settings: {
    readonly locale: string;
    readonly functionLanguage: FormulaLanguageSetting;
    readonly dateOrderPreference: DateOrderPreference;
    readonly decimalSeparator: string;
    readonly thousandsSeparator: string;
  },
): SpreadsheetSettingsPreview {
  const resolvedFunctionLanguage = resolveFormulaLocale({
    locale: settings.locale,
    functionLanguage: settings.functionLanguage,
  });
  const resolvedDateOrder = settings.dateOrderPreference === "browser"
    ? resolveTemporalLocale(settings.locale).dateOrder.toUpperCase()
    : settings.dateOrderPreference.toUpperCase();
  const resolvedSeparators = resolveNumericSeparators({
    locale: settings.locale,
    decimalSeparator: settings.decimalSeparator,
    thousandsSeparator: settings.thousandsSeparator,
  });

  return {
    resolvedFunctionLanguage,
    resolvedDateOrder,
    resolvedSeparators,
    defaultCurrencySymbol: resolveDefaultCurrencySymbol(settings.locale),
  };
}

export function getBuiltinDisplayFormatValues(
  currencySymbol: string,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): Set<string> {
  return new Set([
    DISPLAY_FORMAT_PLAIN_TEXT,
    DISPLAY_FORMAT_NUMBER,
    DISPLAY_FORMAT_PERCENT,
    DISPLAY_FORMAT_SCIENTIFIC,
    buildCurrencyDisplayFormat(currencySymbol),
    buildCurrencyDisplayFormat(currencySymbol, true),
    DISPLAY_FORMAT_DATE,
    DISPLAY_FORMAT_TIME,
    DISPLAY_FORMAT_DATE_TIME,
    getTimeDisplayFormat(locale),
    getDateTimeDisplayFormat(locale, dateOrderPreference),
    DISPLAY_FORMAT_DURATION,
  ]);
}

export function getDisplayFormatMenuSections({
  currencySymbol,
  locale,
  dateOrderPreference,
  includeCustom = true,
}: {
  currencySymbol: string;
  locale: string | undefined;
  dateOrderPreference: DateOrderPreference;
  includeCustom?: boolean;
}): DisplayFormatMenuOption[][] {
  const sections: DisplayFormatMenuOption[][] = [
    [
      { id: "automatic", labelKey: "toolbar.displayFormat.automatic" },
      { id: "plain-text", labelKey: "toolbar.displayFormat.plainText", displayFormat: DISPLAY_FORMAT_PLAIN_TEXT },
    ],
    [
      { id: "number", labelKey: "toolbar.displayFormat.number", displayFormat: DISPLAY_FORMAT_NUMBER, previewKind: "number" },
      { id: "percent", labelKey: "toolbar.displayFormat.percent", displayFormat: DISPLAY_FORMAT_PERCENT, previewKind: "percent" },
      { id: "scientific", labelKey: "toolbar.displayFormat.scientific", displayFormat: DISPLAY_FORMAT_SCIENTIFIC, previewKind: "number" },
    ],
    [
      {
        id: "currency",
        labelKey: "toolbar.displayFormat.currency",
        displayFormat: buildCurrencyDisplayFormat(currencySymbol),
        previewKind: "number",
      },
      {
        id: "currency-rounded",
        labelKey: "toolbar.displayFormat.currencyRounded",
        displayFormat: buildCurrencyDisplayFormat(currencySymbol, true),
        previewKind: "number",
      },
    ],
    [
      {
        id: "date",
        labelKey: "toolbar.displayFormat.date",
        displayFormat: DISPLAY_FORMAT_DATE,
        previewKind: "date",
      },
      {
        id: "time",
        labelKey: "toolbar.displayFormat.time",
        displayFormat: getTimeDisplayFormat(locale),
        previewKind: "time",
      },
      {
        id: "date-time",
        labelKey: "toolbar.displayFormat.dateTime",
        displayFormat: getDateTimeDisplayFormat(locale, dateOrderPreference),
        previewKind: "date-time",
      },
      {
        id: "duration",
        labelKey: "toolbar.displayFormat.duration",
        displayFormat: DISPLAY_FORMAT_DURATION,
        previewKind: "duration",
      },
    ],
  ];

  if (includeCustom) {
    sections.push([
      { id: "custom-format", labelKey: "toolbar.displayFormat.customFormat", kind: "custom" },
    ]);
  }

  return sections;
}

function getDisplayFormatPreviewCell(kind: DisplayFormatMenuOption["previewKind"]): CellData | undefined {
  switch (kind) {
    case "number":
      return DISPLAY_FORMAT_NUMBER_PREVIEW_CELL;
    case "percent":
      return DISPLAY_FORMAT_PERCENT_PREVIEW_CELL;
    case "date":
      return DISPLAY_FORMAT_DATE_PREVIEW_CELL;
    case "time":
      return DISPLAY_FORMAT_TIME_PREVIEW_CELL;
    case "date-time":
      return DISPLAY_FORMAT_DATE_TIME_PREVIEW_CELL;
    case "duration":
      return DISPLAY_FORMAT_DURATION_PREVIEW_CELL;
    default:
      return undefined;
  }
}

function normalizePreviewWhitespace(
  display: string,
  locale: string | undefined,
  decimalSeparator: string,
  thousandsSeparator: string,
): string {
  const resolvedSeparators = resolveNumericSeparators({
    locale,
    decimalSeparator,
    thousandsSeparator,
  });
  if (/^\s+$/.test(resolvedSeparators.thousandsSeparator)) {
    return display.split(resolvedSeparators.thousandsSeparator).join("\u00a0");
  }
  return display;
}

export function formatDisplayFormatPreview(
  cell: DeepReadonly<CellData>,
  displayFormat: string,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
  functionLanguage: FormulaLanguageSetting | undefined,
) {
  const display = formatCellDisplay(
    {
      ...cell,
      format: {
        ...cell.format,
        displayFormat,
      },
    },
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );

  const {fill: _fill, ...plain} = display;
  return {
    ...plain,
    text: normalizePreviewWhitespace(display.text, locale, decimalSeparator, thousandsSeparator),
  };
}

export function getDisplayFormatPreview(
  option: DisplayFormatMenuOption,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  decimalSeparator: string,
  thousandsSeparator: string,
  functionLanguage: FormulaLanguageSetting | undefined,
): string {
  const previewCell = getDisplayFormatPreviewCell(option.previewKind);
  if (!previewCell || !option.displayFormat) return "";

  return formatDisplayFormatPreview(
    previewCell,
    option.displayFormat,
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  ).text;
}

function isSimplePercentDisplayFormatValue(displayFormat: string | undefined): boolean {
  const trimmed = displayFormat?.trim();
  return trimmed === "0%" || /^0\.[#0?]+%$/.test(trimmed ?? "");
}

export function getDisplayFormatUiLabel(
  displayFormat: string | undefined,
  currencySymbol: string,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
  t: (key: DisplayFormatLabelKey, values?: Record<string, string | number>) => string,
): string {
  if (isSimplePercentDisplayFormatValue(displayFormat)) {
    return t("toolbar.displayFormat.percent");
  }

  const regional = isRegionalDateDisplayFormat(displayFormat);
  if (regional) return t(regional === DISPLAY_FORMAT_DATE ? "toolbar.displayFormat.date" : "toolbar.displayFormat.dateTime");

  switch (displayFormat) {
    case undefined:
      return t("toolbar.displayFormat.automatic");
    case DISPLAY_FORMAT_PLAIN_TEXT:
      return t("toolbar.displayFormat.plainText");
    case DISPLAY_FORMAT_NUMBER:
      return t("toolbar.displayFormat.number");
    case DISPLAY_FORMAT_SCIENTIFIC:
      return t("toolbar.displayFormat.scientific");
    case buildCurrencyDisplayFormat(currencySymbol):
      return t("toolbar.displayFormat.currency");
    case buildCurrencyDisplayFormat(currencySymbol, true):
      return t("toolbar.displayFormat.currencyRounded");
    case DISPLAY_FORMAT_DATE:
      return t("toolbar.displayFormat.date");
    case DISPLAY_FORMAT_TIME:
    case getTimeDisplayFormat(locale):
      return t("toolbar.displayFormat.time");
    case DISPLAY_FORMAT_DATE_TIME:
    case getDateTimeDisplayFormat(locale, dateOrderPreference):
      return t("toolbar.displayFormat.dateTime");
    case DISPLAY_FORMAT_DURATION:
      return t("toolbar.displayFormat.duration");
    default:
      return t("toolbar.displayFormat.custom");
  }
}

export function isCustomDisplayFormatValue(
  value: string | undefined,
  currencySymbol: string,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): value is string {
  return !!value
    && !getBuiltinDisplayFormatValues(currencySymbol, locale, dateOrderPreference).has(value);
}

export function getPreviewCellForDisplayFormat(
  displayFormat: string,
  currencySymbol: string,
  locale: string | undefined,
  dateOrderPreference: DateOrderPreference,
): CellData {
  if (isSimplePercentDisplayFormatValue(displayFormat)) {
    return DISPLAY_FORMAT_PERCENT_PREVIEW_CELL;
  }

  switch (displayFormat) {
    case DISPLAY_FORMAT_DATE:
      return DISPLAY_FORMAT_DATE_PREVIEW_CELL;
    case DISPLAY_FORMAT_TIME:
    case getTimeDisplayFormat(locale):
      return DISPLAY_FORMAT_TIME_PREVIEW_CELL;
    case DISPLAY_FORMAT_DATE_TIME:
    case getDateTimeDisplayFormat(locale, dateOrderPreference):
      return DISPLAY_FORMAT_DATE_TIME_PREVIEW_CELL;
    case DISPLAY_FORMAT_DURATION:
      return DISPLAY_FORMAT_DURATION_PREVIEW_CELL;
    case buildCurrencyDisplayFormat(currencySymbol):
    case buildCurrencyDisplayFormat(currencySymbol, true):
    case DISPLAY_FORMAT_NUMBER:
    case DISPLAY_FORMAT_SCIENTIFIC:
    case DISPLAY_FORMAT_PLAIN_TEXT:
    default:
      return DISPLAY_FORMAT_NUMBER_PREVIEW_CELL;
  }
}
