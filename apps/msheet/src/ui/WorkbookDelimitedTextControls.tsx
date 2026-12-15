import {useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {DelimitedTextParseError, parseDelimitedText, sniffDelimiter, getWorkbookDelimitedTextExportReadModel,
  WORKBOOK_DELIMITED_TEXT_MAX_FIELDS, WORKBOOK_DELIMITED_TEXT_MAX_LENGTH, type DelimitedTextDelimiter, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookRowImportOptions} from "./spreadsheet-ui-session";
import {WorkbookDelimitedTextImportDialog} from "./WorkbookDelimitedTextImportDialog";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {MessageBanner} from "./WorkbookMessageBanner";
import type {MessageAreaItem} from "./WorkbookMessageArea";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useSurfaceModalHost, type SurfaceModalHost} from "./surface-modal-host";

/**
 * CSV/TSV import and export. The import preview holds the single modal slot (`delimitedImport`): the workspace passes
 * its slot (it calls this hook above its own slot provider); elsewhere the enclosing or a component-local slot is used.
 */
export function useWorkbookDelimitedTextControls(session: WorkbookSession, displayLanguage?: DisplayLanguageSetting, slot?: SurfaceModalHost) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const input = useRef<HTMLInputElement>(null), generation = useRef(0), committing = useRef(false);
  const [busy, setBusy] = useState(false), [failure, setFailure] = useState<{text: string; id: number} | null>(null), failures = useRef(0);
  // Each failure is a new message-area notice.
  const setError = (text: string | null) => setFailure(text === null ? null : {text, id: ++failures.current});
  const error = failure?.text ?? null;
  const ownHost = useSurfaceModalHost(), host = slot ?? ownHost, latestHost = useRef(host); latestHost.current = host;
  // The modal args hold the sniffed split; a delimiter override for the same file re-splits it here.
  const [resplit, setResplit] = useState<{request: number; delimiter: DelimitedTextDelimiter; rows: string[][]} | null>(null);
  const opened = host.modal?.id === "delimitedImport" ? host.modal.args : null;
  const preview = opened && resplit?.request === opened.request ? {...opened, ...resplit} : opened;
  const setPreview = (next: {name: string; fileName: string; text: string; delimiter: DelimitedTextDelimiter; rows: string[][]; request: number} | null) => {
    if (next) latestHost.current.open({id: "delimitedImport", args: next});
    else latestHost.current.close("delimitedImport");
  };
  useLayoutEffect(() => {
    generation.current++; committing.current = false; setBusy(false); setError(null); setPreview(null);
    return () => {generation.current++;};
  }, [session]);
  const parse = (text: string, delimiter: DelimitedTextDelimiter) => parseDelimitedText(text, {delimiter,
    maxLength: WORKBOOK_DELIMITED_TEXT_MAX_LENGTH, maxFields: WORKBOOK_DELIMITED_TEXT_MAX_FIELDS, preserveFieldLineEndings: true});
  const parseError = (cause: unknown) => cause instanceof DelimitedTextParseError
    ? t(cause.code === "unterminatedQuotedField" ? "toolbar.importDelimitedTextInvalid" : "toolbar.delimitedTextLimit")
    : t("toolbar.importDelimitedTextError");
  /** Reads `file` into the import preview; resolves whether the preview opened (failures post their own notice). */
  const importFile = async (file: File): Promise<boolean> => {
    if (committing.current || session.snapshot().editing) return false;
    setBusy(true); setError(null); setPreview(null);
    const request = ++generation.current;
    try {
      if (file.size > WORKBOOK_DELIMITED_TEXT_MAX_LENGTH) throw new DelimitedTextParseError("textLimit", 0);
      const text = await file.text();
      if (generation.current !== request) return false;
      // The sniffed delimiter, else the file type's; the preview offers an override.
      const body = text.replace(/^\uFEFF/, ""), delimiter = sniffDelimiter(body)
        ?? (/\.tsv$/i.test(file.name) || file.type === "text/tab-separated-values" ? "\t" : ",");
      const rows = parse(body, delimiter);
      const fileName = file.name.split(/[\\/]/).pop() ?? "", name = fileName.replace(/\.(csv|tsv)$/i, "");
      // The slot holds one modal: a dialog opened while the file was read keeps it, and the file is not imported.
      const holder = latestHost.current.modal;
      if (holder && holder.id !== "delimitedImport") {setError(t("delimitedImport.blockedByDialog", {name: fileName})); return false;}
      setPreview({name, fileName, text: body, delimiter, rows, request});
      return true;
    } catch (cause) {
      if (generation.current === request) setError(parseError(cause));
      return false;
    } finally {
      if (generation.current === request) setBusy(false);
    }
  };
  /** Re-split the previewed file with another delimiter; a parse failure keeps the previous split and shows the error. */
  const changeDelimiter = (delimiter: DelimitedTextDelimiter) => {
    if (!preview || committing.current) return;
    try {setResplit({request: preview.request, delimiter, rows: parse(preview.text, delimiter)}); setError(null);}
    catch (cause) {setError(parseError(cause));}
  };
  const applyImport = async (options: WorkbookRowImportOptions) => {
    if (!preview || committing.current || generation.current !== preview.request) return;
    const request = preview.request;
    committing.current = true; setBusy(true); setError(null);
    try {
      const result = await session.importRows(preview.name, preview.rows, options);
      if (generation.current !== request) return;
      if (result.status === "rejected") {setError(t("toolbar.importDelimitedTextError")); return;}
      generation.current++; setPreview(null); setBusy(false); committing.current = false;
      document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus();
    } catch {
      if (generation.current === request) setError(t("toolbar.importDelimitedTextError"));
    } finally {
      if (generation.current === request) {committing.current = false; setBusy(false);}
    }
  };
  const cancelImport = () => {
    if (committing.current) return;
    generation.current++; setPreview(null); setBusy(false); setError(null);
  };
  /**
   * Downloads the active sheet as `{fileName}.{kind}` (default: the sheet name). Returns the failure message, or null
   * once the download started; nothing runs while editing, importing or previewing an import.
   */
  const exportAs = (kind: "csv" | "tsv", fileName?: string): string | null => {
    if (busy || preview || session.snapshot().editing) return t("toolbar.exportDelimitedTextError");
    try {
      const model = getWorkbookDelimitedTextExportReadModel(session.snapshot(), kind === "csv" ? "," : "\t");
      if (model.status !== "available") return t(model.reason === "textLimit" || model.reason === "calculationLimit"
        ? "toolbar.delimitedTextLimit" : "toolbar.exportDelimitedTextError");
      const name = fileName ?? (model.sheetName.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim() || "Sheet");
      const url = URL.createObjectURL(new Blob([model.text], {type: kind === "csv" ? "text/csv;charset=utf-8" : "text/tab-separated-values;charset=utf-8"}));
      const anchor = document.createElement("a");
      try {
        anchor.href = url; anchor.download = `${name}.${kind}`; anchor.style.display = "none";
        document.body.appendChild(anchor); anchor.click();
      } finally {anchor.remove(); URL.revokeObjectURL(url);}
      return null;
    } catch {return t("toolbar.exportDelimitedTextError");}
  };
  const exportFile = (kind: "csv" | "tsv") => {
    if (busy || preview || session.snapshot().editing) return;
    setError(exportAs(kind));
  };
  const disabled = !!snapshot.editing || busy || preview !== null;
  // The import/export error goes to the message area; while the preview is open the dialog shows it instead.
  const notice: MessageAreaItem | null = failure && !preview ? {id: `delimited-text-error:${failure.id}`, tier: "error", render: () =>
    <MessageBanner tone="danger" testId="delimited-text-import-error" dismissLabel={t("feedback.dismiss")} onDismiss={() => setFailure(null)}>{failure.text}</MessageBanner>} : null;
  return {disabled, error, notice, preview, busy, applyImport, cancelImport, changeDelimiter, exportAs,
    /** The import preview for a picked file (File > Open hands CSV/TSV files here). */
    importFile, commands: [
    {id: "file-import-delimited", enabled: !disabled, run: () => input.current?.click()},
    {id: "file-export-csv", enabled: !disabled, run: () => exportFile("csv")},
    {id: "file-export-tsv", enabled: !disabled, run: () => exportFile("tsv")},
  ], fileInput: <input ref={input} type="file" accept=".csv,.tsv,text/csv,text/tab-separated-values" hidden
    data-testid="delimited-text-file-input" onChange={event => {
      const file = event.currentTarget.files?.[0]; event.currentTarget.value = "";
      if (file) void importFile(file);
    }} />};
}
/** The file input and the import preview; the File menu runs the commands and `controls.notice` goes to the message area. */
export function WorkbookDelimitedTextControlsView({controls, displayLanguage}: {
  controls: ReturnType<typeof useWorkbookDelimitedTextControls>; displayLanguage?: DisplayLanguageSetting;
}) {
  return <>{controls.fileInput}
    {controls.preview ? <ToolbarFloatingContent><WorkbookDelimitedTextImportDialog key={controls.preview.request} name={controls.preview.fileName} sheetName={controls.preview.name} rows={controls.preview.rows}
      delimiter={controls.preview.delimiter} onDelimiterChange={controls.changeDelimiter} busy={controls.busy} error={controls.error} onImport={options => {void controls.applyImport(options);}} onCancel={controls.cancelImport} displayLanguage={displayLanguage} /></ToolbarFloatingContent> : null}</>;
}

