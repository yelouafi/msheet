import {useCallback, useRef, useState} from "react";
import {DisplayFormatPickerView} from "./DisplayFormatPickerView";
import {Popover} from "./kit/Popover";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {getWorkbookNumberFormatPreviewReadModel, type getWorkbookToolbarFormattingReadModel, type WorkbookSession, type WorkbookSessionSnapshot} from "./spreadsheet-ui-session";

export function WorkbookNumberFormatControls({snapshot, model, displayLanguage, onCommand}: {
  snapshot: WorkbookSessionSnapshot;
  model: ReturnType<typeof getWorkbookToolbarFormattingReadModel>; displayLanguage?: DisplayLanguageSetting;
  onCommand: (command: Parameters<WorkbookSession["execute"]>[0]) => void;
}) {
  const {t} = getUiStrings(displayLanguage), picker = useRef<HTMLDivElement>(null);
  const [draft, setDraft] = useState(""), [open, setOpen] = useState(false);
  const close = useCallback(() => setOpen(false), []);
  const focusPicker = () => picker.current?.querySelector<HTMLButtonElement>('[data-testid="workbook-number-format"]')?.focus();
  const preview = getWorkbookNumberFormatPreviewReadModel(snapshot, draft);
  const apply = (value: string | undefined) => {
    if (model.enabled) onCommand({kind: "session.formatSelection", format: {displayFormat: value || null}});
  };
  return <fieldset disabled={!model.enabled} className="flex min-w-0 items-center gap-1">
    {/* The custom format dialog is anchored to the picker; Escape and Cancel return focus to the picker's button. */}
    <div ref={picker}><DisplayFormatPickerView {...model.numberFormatSettings} displayLanguage={displayLanguage} value={model.currentDisplayFormat}
      includeCustom onCustomFormat={() => {setDraft(model.currentDisplayFormat ?? ""); setOpen(true);}}
      testId="workbook-number-format" onChange={apply} /></div>
    <div data-testid="workbook-custom-number-format" className="relative">
      <Popover open={open} keepMounted dialog label={t("toolbar.customFormat.title")} anchorRef={picker} onClose={close} onReturnFocus={focusPicker} className="w-[300px] max-w-[85vw]">
      <form className="flex flex-col gap-2 p-3"
        onSubmit={event => {event.preventDefault(); if (!model.enabled) return; setOpen(false); apply(draft);}}>
        <label className="text-sm">{t("toolbar.customFormat.formatPattern")}<input data-testid="workbook-number-format-pattern" className="mt-1 w-full rounded border border-gray-300 p-1"
          value={draft} onChange={event => setDraft(event.target.value)} /></label>
        <div className="rounded border border-gray-200 bg-gray-50 p-2 text-sm">
          <div>{t("toolbar.customFormat.preview")}</div>
          <div className="text-xs text-gray-500">{preview.sourceLabel === undefined ? t("toolbar.customFormat.usingSample")
            : t("toolbar.customFormat.usingCell", {label: preview.sourceLabel, input: preview.input})}</div>
          <output data-testid="workbook-number-format-preview" className="block truncate text-lg" style={{whiteSpace: "pre", color: preview.display.color ?? undefined}}>{preview.display.text}</output>
        </div>
        <div className="flex gap-2">
          <button type="submit" className="rounded border px-2 py-1 text-sm">{t("toolbar.customFormat.apply")}</button>
          <button type="button" className="rounded border px-2 py-1 text-sm" onClick={() => {setOpen(false); focusPicker();}}>{t("toolbar.customFormat.cancel")}</button>
        </div>
      </form>
      </Popover>
    </div>
  </fieldset>;
}
