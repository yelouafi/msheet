import {useEffect, useRef, useState} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import type {SpreadsheetSettings} from "./spreadsheet-ui-session";
import {getToolbarSettingsModalModel} from "./toolbar-settings-options";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {Checkbox} from "./kit/Checkbox";
import {InlineError} from "./kit/InlineError";

/**
 * Workbook settings and the browser display language as one draft. `onSave` resolves true when the dialog may close;
 * Cancel, Close and Escape close it at any time (a pending save is then ignored by its owner). `saveAsDefault` is a
 * one-shot request, unchecked on every open, to also keep the saved regional settings for new and imported workbooks.
 */
export function SettingsModalView({
  returnFocusToGrid,
  pending = false,
  error,
  initialSettings,
  initialDisplayLanguage,
  canSaveAsDefault = false,
  onClose,
  onSave,
}: {
  returnFocusToGrid?: () => void;
  pending?: boolean;
  error?: string;
  initialSettings: SpreadsheetSettings;
  initialDisplayLanguage: DisplayLanguageSetting;
  canSaveAsDefault?: boolean;
  onClose: () => void;
  onSave: (settings: SpreadsheetSettings, displayLanguage: DisplayLanguageSetting, saveAsDefault: boolean) => boolean | Promise<boolean>;
}) {
  const dialog = useRef<ModalDialogHandle>(null), first = useRef<HTMLSelectElement>(null);
  const [draft, setDraft] = useState<SpreadsheetSettings>(initialSettings);
  const [draftDisplayLanguage, setDraftDisplayLanguage] = useState<DisplayLanguageSetting>(initialDisplayLanguage);
  const [saveAsDefault, setSaveAsDefault] = useState(false);

  useEffect(() => {
    setDraft(initialSettings);
  }, [initialSettings]);

  useEffect(() => {
    setDraftDisplayLanguage(initialDisplayLanguage);
  }, [initialDisplayLanguage]);

  const close = () => dialog.current?.close();
  const save = () => {
    if (pending) return;
    // A synchronous answer (only the display language changed) closes in the same event.
    const handled = onSave(draft, draftDisplayLanguage, canSaveAsDefault && saveAsDefault);
    if (handled === true) close();
    else if (handled) void handled.then(ok => {if (ok) close();});
  };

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
  const options = (items: readonly {value: string; label: string}[]) => items.map(option =>
    <option key={option.value || "auto"} value={option.value}>{option.label}</option>);

  return (
    <ModalDialog
      ref={dialog}
      title={t("settings.title")}
      label={t("settings.dialogLabel")}
      size="lg"
      initialFocusRef={first}
      onClose={onClose}
      onReturnFocus={returnFocusToGrid}
      footer={<>
        <Button onClick={close}>{t("settings.cancel")}</Button>
        <Button variant="primary" disabled={pending} onClick={save}>{t("settings.apply")}</Button>
      </>}
    >
      <fieldset disabled={pending} className="mt-4 grid grid-cols-2 gap-x-4 gap-y-3">
        <Field label={t("settings.locale")}>
          <Select ref={first} className="w-full" value={draft.locale}
            onChange={event => {const locale = event.target.value; setDraft(current => ({...current, locale}));}}>
            {options(localeOptions)}
          </Select>
        </Field>
        <Field label={t("settings.displayLanguage")}>
          <Select className="w-full" value={draftDisplayLanguage}
            onChange={event => setDraftDisplayLanguage(event.target.value as DisplayLanguageSetting)}>
            {options(displayLanguageOptions)}
          </Select>
        </Field>
        <Field label={t("settings.functionLanguage")}>
          <Select className="w-full" value={draft.functionLanguage}
            onChange={event => {const functionLanguage = event.target.value as SpreadsheetSettings["functionLanguage"]; setDraft(current => ({...current, functionLanguage}));}}>
            {options(functionLanguageOptions)}
          </Select>
        </Field>
        <Field label={t("settings.dateOrder")}>
          <Select className="w-full" value={draft.dateOrderPreference}
            onChange={event => {const dateOrderPreference = event.target.value as SpreadsheetSettings["dateOrderPreference"]; setDraft(current => ({...current, dateOrderPreference}));}}>
            {options(dateOrderOptions)}
          </Select>
        </Field>
        {/* Currency and the two separators: short values, one row. */}
        <div className="col-span-2 grid grid-cols-3 gap-x-4">
          <Field label={t("settings.defaultCurrency")}>
            <TextInput className="w-full" value={draft.currencySymbol} placeholder={settingsPreview.defaultCurrencySymbol}
              onChange={event => {const currencySymbol = event.target.value; setDraft(current => ({...current, currencySymbol}));}} />
          </Field>
          <Field label={t("settings.decimalSeparator")}>
            <TextInput className="w-full" value={draft.decimalSeparator} placeholder={decimalSeparatorPlaceholder}
              onChange={event => {const decimalSeparator = event.target.value; setDraft(current => ({...current, decimalSeparator}));}} />
          </Field>
          <Field label={t("settings.thousandsSeparator")}>
            <TextInput className="w-full" value={draft.thousandsSeparator} placeholder={thousandsSeparatorPlaceholder}
              onChange={event => {const thousandsSeparator = event.target.value; setDraft(current => ({...current, thousandsSeparator}));}} />
          </Field>
        </div>
        <p className="col-span-2 text-caption text-fg-muted">
          {t("settings.separatorDefaultsHint")}
        </p>
        {canSaveAsDefault ? <Checkbox className="col-span-2 mt-1 justify-self-start" label={t("settings.saveRegionalDefault")} checked={saveAsDefault}
          onChange={event => setSaveAsDefault(event.target.checked)} /> : null}
      </fieldset>
      {error ? <InlineError className="mt-3">{error}</InlineError> : null}
    </ModalDialog>
  );
}
