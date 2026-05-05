import {
  useEffect,
  useId,
  useState,
} from "react";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import {
  getSpreadsheetSettingsPreview,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import {
  getResolvedUiLanguageLabel,
  getResolvedUiLanguageName,
  getUiMessage,
} from "./ui-i18n";

const DATE_ORDER_OPTIONS: Array<{ value: SpreadsheetSettings["dateOrderPreference"]; label: string }> = [
  { value: "dmy", label: "DMY" },
  { value: "mdy", label: "MDY" },
];

const LOCALE_OPTIONS: readonly SpreadsheetSettings["locale"][] = ["en-US", "fr-FR"];
const FUNCTION_LANGUAGE_OPTIONS: readonly SpreadsheetSettings["functionLanguage"][] = ["", "en", "fr"];
const DISPLAY_LANGUAGE_OPTIONS: readonly DisplayLanguageSetting[] = ["", "en", "fr"];

export function SettingsModal({
  initialSettings,
  initialDisplayLanguage,
  onCancel,
  onSave,
}: {
  initialSettings: SpreadsheetSettings;
  initialDisplayLanguage: DisplayLanguageSetting;
  onCancel: () => void;
  onSave: (settings: SpreadsheetSettings, displayLanguage: DisplayLanguageSetting) => void;
}) {
  const dialogId = useId();
  const [draft, setDraft] = useState<SpreadsheetSettings>(initialSettings);
  const [draftDisplayLanguage, setDraftDisplayLanguage] = useState<DisplayLanguageSetting>(initialDisplayLanguage);

  useEffect(() => {
    setDraft(initialSettings);
  }, [initialSettings]);

  useEffect(() => {
    setDraftDisplayLanguage(initialDisplayLanguage);
  }, [initialDisplayLanguage]);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onCancel]);

  const uiLanguage = resolveDisplayLanguage({ displayLanguage: draftDisplayLanguage });
  const settingsPreview = getSpreadsheetSettingsPreview(draft);
  const localeOptions = LOCALE_OPTIONS.map((value) => ({
    value,
    label: getUiMessage(
      uiLanguage,
      value === "fr-FR" ? "language.frenchFrance" : "language.englishUnitedStates",
    ),
  }));
  const functionLanguageOptions = FUNCTION_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: value === ""
      ? getUiMessage(uiLanguage, "common.autoCurrent", {
        value: getResolvedUiLanguageName(uiLanguage, settingsPreview.resolvedFunctionLanguage),
      })
      : getResolvedUiLanguageName(uiLanguage, value),
  }));
  const displayLanguageOptions = DISPLAY_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: getResolvedUiLanguageLabel(uiLanguage, value),
  }));
  const formatSeparatorLabel = (value: string) => {
    if (value === "") return getUiMessage(uiLanguage, "common.none");
    if (/^\s+$/.test(value)) return getUiMessage(uiLanguage, "common.space");
    return `"${value}"`;
  };
  const t = (key: Parameters<typeof getUiMessage>[1], values?: Record<string, string | number>) =>
    getUiMessage(uiLanguage, key, values);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <div
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("settings.dialogLabel")}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("settings.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onCancel}
            aria-label={t("settings.close")}
          >
            {t("settings.close")}
          </button>
        </div>
        <div className="mt-4 space-y-4">
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.locale")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.locale}
              onChange={(event) => setDraft((current) => ({
                ...current,
                locale: event.target.value,
              }))}
            >
              {localeOptions.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.displayLanguage")}
            </span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draftDisplayLanguage}
              onChange={(event) => setDraftDisplayLanguage(event.target.value as DisplayLanguageSetting)}
            >
              {displayLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.functionLanguage")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.functionLanguage}
              onChange={(event) => setDraft((current) => ({
                ...current,
                functionLanguage: event.target.value as SpreadsheetSettings["functionLanguage"],
              }))}
            >
              {functionLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>
                  {option.label}
                </option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.defaultCurrency")}</span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.currencySymbol}
              placeholder={settingsPreview.defaultCurrencySymbol}
              onChange={(event) => setDraft((current) => ({
                ...current,
                currencySymbol: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.dateOrder")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.dateOrderPreference}
              onChange={(event) => setDraft((current) => ({
                ...current,
                dateOrderPreference: event.target.value as SpreadsheetSettings["dateOrderPreference"],
              }))}
            >
              <option value="browser">{t("common.autoCurrent", { value: settingsPreview.resolvedDateOrder })}</option>
              {DATE_ORDER_OPTIONS.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.decimalSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.decimalSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(settingsPreview.resolvedSeparators.decimalSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                decimalSeparator: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.thousandsSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.thousandsSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(settingsPreview.resolvedSeparators.thousandsSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                thousandsSeparator: event.target.value,
              }))}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            {t("settings.separatorDefaultsHint")}
          </p>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onCancel}
          >
            {t("settings.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
            onClick={() => onSave(draft, draftDisplayLanguage)}
          >
            {t("settings.apply")}
          </button>
        </div>
      </div>
    </div>
  );
}
