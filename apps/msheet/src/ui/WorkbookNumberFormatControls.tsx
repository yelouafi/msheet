import {useState} from "react";
import {DisplayFormatPickerView} from "./DisplayFormatPickerView";
import {useDetailsPopup} from "./use-details-popup";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {getWorkbookNumberFormatPreviewReadModel, type getWorkbookToolbarFormattingReadModel, type WorkbookSession, type WorkbookSessionSnapshot} from "./spreadsheet-ui-session";

export function WorkbookNumberFormatControls({snapshot, model, displayLanguage, onCommand}: {
  snapshot: WorkbookSessionSnapshot;
  model: ReturnType<typeof getWorkbookToolbarFormattingReadModel>; displayLanguage?: DisplayLanguageSetting;
  onCommand: (command: Parameters<WorkbookSession["execute"]>[0]) => void;
}) {
  const {t} = getUiStrings(displayLanguage), {root, left, measure, onKeyDown} = useDetailsPopup(300);
  const [draft, setDraft] = useState(""), [open, setOpen] = useState(false);
  const focusPicker = () => root.current?.parentElement?.querySelector<HTMLButtonElement>('[data-testid="workbook-number-format"]')?.focus();
  const preview = getWorkbookNumberFormatPreviewReadModel(snapshot, draft);
  const apply = (value: string | undefined) => {
    if (model.enabled) onCommand({kind: "session.formatSelection", format: {displayFormat: value || null}});
  };
  return <fieldset disabled={!model.enabled} className="flex min-w-0 items-center gap-1">
    <DisplayFormatPickerView {...model.numberFormatSettings} displayLanguage={displayLanguage} value={model.currentDisplayFormat}
      includeCustom onCustomFormat={() => {setDraft(model.currentDisplayFormat ?? ""); setOpen(true); requestAnimationFrame(() => root.current?.querySelector("input")?.focus());}}
      testId="workbook-number-format" onChange={apply} />
    <details open={open} ref={root} data-testid="workbook-custom-number-format" className="relative" onToggle={measure} onKeyDown={event => {onKeyDown(event); if (event.key === "Escape") {setOpen(false); focusPicker();}}}>
      <summary className="hidden">{t("toolbar.customFormat.title")}</summary>
      <form hidden={!open} style={{left}} className="absolute top-full z-50 mt-1 flex w-[300px] max-w-[85vw] flex-col gap-2 rounded border border-gray-200 bg-white p-3 shadow-lg"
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
    </details>
  </fieldset>;
}
