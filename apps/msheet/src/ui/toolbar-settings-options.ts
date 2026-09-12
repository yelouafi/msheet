import {
  resolveDisplayLanguage,
  type DisplayLanguageSetting,
} from "./display-language";
import {
  getSpreadsheetSettingsPreview,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import {
  getResolvedUiLanguageLabel,
  getResolvedUiLanguageName,
  getUiMessage,
  type UiMessageKey,
} from "./ui-messages";

interface SettingsSelectOption<T extends string = string> {
  value: T;
  label: string;
}

const DATE_ORDER_OPTIONS: Array<SettingsSelectOption<SpreadsheetSettings["dateOrderPreference"]>> = [
  { value: "dmy", label: "DMY" },
  { value: "mdy", label: "MDY" },
  { value: "ymd", label: "YMD" },
];

const LOCALE_OPTIONS: readonly SpreadsheetSettings["locale"][] = ["en-US", "fr-FR"];
const FUNCTION_LANGUAGE_OPTIONS: readonly SpreadsheetSettings["functionLanguage"][] = ["", "en", "fr"];
const DISPLAY_LANGUAGE_OPTIONS: readonly DisplayLanguageSetting[] = ["", "en", "fr"];

export function getToolbarSettingsModalModel(
  draft: SpreadsheetSettings,
  draftDisplayLanguage: DisplayLanguageSetting,
) {
  const uiLanguage = resolveDisplayLanguage({ displayLanguage: draftDisplayLanguage });
  const settingsPreview = getSpreadsheetSettingsPreview(draft);
  const t = (key: UiMessageKey, values?: Record<string, string | number>) =>
    getUiMessage(uiLanguage, key, values);

  const formatSeparatorLabel = (value: string) => {
    if (value === "") return t("common.none");
    if (/^\s+$/.test(value)) return t("common.space");
    return `"${value}"`;
  };

  const localeOptions: Array<SettingsSelectOption<SpreadsheetSettings["locale"]>> =
    LOCALE_OPTIONS.map((value) => ({
      value,
      label: t(
        value === "fr-FR"
          ? "language.frenchFrance"
          : "language.englishUnitedStates",
      ),
    }));
  const functionLanguageOptions: Array<SettingsSelectOption<SpreadsheetSettings["functionLanguage"]>> =
    FUNCTION_LANGUAGE_OPTIONS.map((value) => ({
      value,
      label: value === ""
        ? t("common.autoCurrent", {
          value: getResolvedUiLanguageName(uiLanguage, settingsPreview.resolvedFunctionLanguage),
        })
        : getResolvedUiLanguageName(uiLanguage, value),
    }));
  const displayLanguageOptions: Array<SettingsSelectOption<DisplayLanguageSetting>> =
    DISPLAY_LANGUAGE_OPTIONS.map((value) => ({
      value,
      label: getResolvedUiLanguageLabel(uiLanguage, value),
    }));
  const dateOrderOptions: Array<SettingsSelectOption<SpreadsheetSettings["dateOrderPreference"]>> = [
    {
      value: "browser",
      label: t("common.autoCurrent", { value: settingsPreview.resolvedDateOrder }),
    },
    ...DATE_ORDER_OPTIONS,
  ];

  return {
    dateOrderOptions,
    decimalSeparatorPlaceholder: t("common.autoCurrent", {
      value: formatSeparatorLabel(settingsPreview.resolvedSeparators.decimalSeparator),
    }),
    displayLanguageOptions,
    functionLanguageOptions,
    localeOptions,
    settingsPreview,
    t,
    thousandsSeparatorPlaceholder: t("common.autoCurrent", {
      value: formatSeparatorLabel(settingsPreview.resolvedSeparators.thousandsSeparator),
    }),
  };
}
