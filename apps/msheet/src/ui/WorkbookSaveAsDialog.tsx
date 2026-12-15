import {useRef, useState} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {RadioGroup} from "./kit/RadioGroup";
import {TextInput} from "./kit/inputs";

export type WorkbookSaveAsFormat = "xlsx" | "msheet" | "csv" | "tsv";
/** The formats in the order the dialog lists them. */
export const WORKBOOK_SAVE_AS_FORMATS: readonly WorkbookSaveAsFormat[] = ["xlsx", "msheet", "csv", "tsv"];

/**
 * A typed file name as the downloaded file's name without its extension: trimmed, without the format's extension when
 * typed (in any case), and with characters file systems reject replaced by "_".
 */
export const workbookSaveAsFileName = (name: string, format: WorkbookSaveAsFormat) =>
  name.trim().replace(new RegExp(`\\.${format}$`, "i"), "").replace(/[\\/:*?"<>|]/g, "_");

/**
 * File > Save as: downloads the workbook (or the current sheet, for CSV/TSV) under a typed name. It never renames or
 * moves the workbook saved in this browser. `onDownload` resolves null once the download started, false when the user
 * cancelled (the dialog stays open, without an error), or the message to show; the dialog stays open on a failure and
 * runs one download at a time. `blocked` holds Download while another download (from the command finder) runs.
 * With `saveToFile`, a .msheet is saved through the browser's save picker (which `onDownload` starts before it waits)
 * rather than downloaded: the button reads Save.
 */
export function WorkbookSaveAsDialog({defaultName, defaultFormat, formats = WORKBOOK_SAVE_AS_FORMATS, blocked = false, saveToFile = false, onDownload, onClose, returnFocusToGrid, displayLanguage}: {
  defaultName: string; defaultFormat: WorkbookSaveAsFormat; formats?: readonly WorkbookSaveAsFormat[]; blocked?: boolean; saveToFile?: boolean;
  onDownload(format: WorkbookSaveAsFormat, fileName: string): Promise<string | null | false>;
  onClose(): void; returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), nameInput = useRef<HTMLInputElement>(null);
  const [name, setName] = useState(defaultName), [format, setFormat] = useState(formats.includes(defaultFormat) ? defaultFormat : formats[0]!);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string | null>(null), pending = useRef(false);
  const fileName = workbookSaveAsFileName(name, format), toFile = saveToFile && format === "msheet";
  const download = async () => {
    if (pending.current || blocked || !fileName) return;
    pending.current = true; setBusy(true); setError(null);
    try {
      const failure = await onDownload(format, fileName);
      pending.current = false; setBusy(false);
      if (failure === null) dialog.current?.close(); else if (failure !== false) setError(failure);
    } catch {
      pending.current = false; setBusy(false); setError(t("file.saveCopyFailed"));
    }
  };
  const path = `${t("menu.file")} > ${t("file.openWorkbook")}`;
  const options = formats.map(value => ({value, label: t(`saveAs.${value}`),
    description: value === "msheet" ? t("saveAs.msheetHint", {path}) : t(`saveAs.${value}Hint`)}));
  return <ModalDialog ref={dialog} testId="workbook-save-as-dialog" size="lg" busy={busy} title={t(toFile ? "saveAs.titleFile" : "saveAs.title")} description={t(toFile ? "saveAs.linkDescription" : "saveAs.description")}
    initialFocusRef={nameInput} onInitialFocus={() => nameInput.current?.select()} canClose={() => !pending.current} onClose={onClose}
    onReturnFocus={returnFocusToGrid} onSubmit={() => void download()}
    footer={<>
      <Button disabled={busy} onClick={() => dialog.current?.close()}>{t("saveAs.cancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy || blocked || !fileName} data-testid="workbook-save-as-download">
        {t(toFile ? busy ? "saveAs.saving" : "saveAs.save" : busy ? "saveAs.downloading" : "saveAs.download")}</Button>
    </>}>
    {/* The extension follows the format choice; it is shown next to the name, not typed. */}
    <div className="mt-4 flex min-w-0 items-end gap-2">
      <Field className="min-w-0 flex-1" label={t("saveAs.fileName")}>
        <TextInput ref={nameInput} data-testid="workbook-save-as-name" value={name} disabled={busy}
          spellCheck={false} autoComplete="off" onChange={event => {setName(event.target.value); setError(null);}} />
      </Field>
      <span className="shrink-0 pb-1.5 text-control text-fg-secondary" data-testid="workbook-save-as-extension">.{format}</span>
    </div>
    <RadioGroup className="mt-4" legend={t("saveAs.format")} value={format} disabled={busy} options={options}
      onChange={next => {setFormat(next); setError(null);}} />
    {error ? <InlineError className="mt-3">{error}</InlineError> : null}
  </ModalDialog>;
}
