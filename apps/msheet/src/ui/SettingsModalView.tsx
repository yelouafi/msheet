import {
  useCallback,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import type { DisplayLanguageSetting } from "./display-language";
import type { SpreadsheetSettings } from "./spreadsheet-ui-session";
import {
  SettingsSelectField,
  SettingsTextField,
} from "./toolbar-settings-fields";
import { getToolbarSettingsModalModel } from "./toolbar-settings-options";

export function SettingsModalView({
  returnFocusToGrid,
  pending = false,
  error,
  initialSettings,
  initialDisplayLanguage,
  onCancel,
  onSave,
}: {
  returnFocusToGrid: () => void;
  pending?: boolean;
  error?: string;
  initialSettings: SpreadsheetSettings;
  initialDisplayLanguage: DisplayLanguageSetting;
  onCancel: () => void;
  onSave: (settings: SpreadsheetSettings, displayLanguage: DisplayLanguageSetting) => void;
}) {
  const dialogId = useId();
  const dialogRef = useRef<HTMLDivElement>(null);
  useEffect(() => {dialogRef.current?.querySelector("select")?.focus();}, []);
  const [draft, setDraft] = useState<SpreadsheetSettings>(initialSettings);
  const [draftDisplayLanguage, setDraftDisplayLanguage] = useState<DisplayLanguageSetting>(initialDisplayLanguage);

  const closeModal = useCallback(() => {
    onCancel();
    returnFocusToGrid();
  }, [onCancel, returnFocusToGrid]);

  const saveModal = useCallback(() => {
    if (!pending) onSave(draft, draftDisplayLanguage);
  }, [draft, draftDisplayLanguage, onSave, pending]);

  useEffect(() => {
    setDraft(initialSettings);
  }, [initialSettings]);

  useEffect(() => {
    setDraftDisplayLanguage(initialDisplayLanguage);
  }, [initialDisplayLanguage]);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") closeModal();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [closeModal]);

  const {
    dateOrderOptions,
    decimalSeparatorPlaceholder,
    displayLanguageOptions,
    functionLanguageOptions,
    localeOptions,
    settingsPreview,
    t,
    thousandsSeparatorPlaceholder,
  } = getToolbarSettingsModalModel(draft, draftDisplayLanguage);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) closeModal();
      }}
    >
      <div
        ref={dialogRef}
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("settings.dialogLabel")}
        className="max-h-[calc(100dvh-32px)] w-full max-w-[420px] overflow-y-auto rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("settings.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={closeModal}
            aria-label={t("settings.close")}
          >
            {t("settings.close")}
          </button>
        </div>
        <fieldset disabled={pending} className="mt-4 space-y-4">
          <SettingsSelectField
            label={t("settings.locale")}
            value={draft.locale}
            options={localeOptions}
            onChange={(locale) => setDraft((current) => ({ ...current, locale }))}
          />
          <SettingsSelectField
            label={t("settings.displayLanguage")}
            value={draftDisplayLanguage}
            options={displayLanguageOptions}
            onChange={setDraftDisplayLanguage}
          />
          <SettingsSelectField
            label={t("settings.functionLanguage")}
            value={draft.functionLanguage}
            options={functionLanguageOptions}
            onChange={(functionLanguage) => setDraft((current) => ({
              ...current,
              functionLanguage,
            }))}
          />
          <SettingsTextField
            label={t("settings.defaultCurrency")}
            value={draft.currencySymbol}
            placeholder={settingsPreview.defaultCurrencySymbol}
            onChange={(currencySymbol) => setDraft((current) => ({
              ...current,
              currencySymbol,
            }))}
          />
          <SettingsSelectField
            label={t("settings.dateOrder")}
            value={draft.dateOrderPreference}
            options={dateOrderOptions}
            onChange={(dateOrderPreference) => setDraft((current) => ({
              ...current,
              dateOrderPreference,
            }))}
          />
          <SettingsTextField
            label={t("settings.decimalSeparator")}
            value={draft.decimalSeparator}
            placeholder={decimalSeparatorPlaceholder}
            onChange={(decimalSeparator) => setDraft((current) => ({
              ...current,
              decimalSeparator,
            }))}
          />
          <SettingsTextField
            label={t("settings.thousandsSeparator")}
            value={draft.thousandsSeparator}
            placeholder={thousandsSeparatorPlaceholder}
            onChange={(thousandsSeparator) => setDraft((current) => ({
              ...current,
              thousandsSeparator,
            }))}
          />
          <p className="text-[12px] text-gray-500">
            {t("settings.separatorDefaultsHint")}
          </p>
        </fieldset>
        {error ? <p role="alert" className="mt-3 text-sm text-red-700">{error}</p> : null}
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={closeModal}
          >
            {t("settings.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
            disabled={pending}
            onClick={saveModal}
          >
            {t("settings.apply")}
          </button>
        </div>
      </div>
    </div>
  );
}
