import {useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {DelimitedTextParseError, parseDelimitedText, getWorkbookDelimitedTextExportReadModel,
  WORKBOOK_DELIMITED_TEXT_MAX_FIELDS, WORKBOOK_DELIMITED_TEXT_MAX_LENGTH, type WorkbookSession} from "./spreadsheet-ui-session";
import {DelimitedTextToolbarControls} from "./toolbar-delimited-text-controls";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function useWorkbookDelimitedTextControls(session: WorkbookSession, displayLanguage?: DisplayLanguageSetting) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const input = useRef<HTMLInputElement>(null), generation = useRef(0), pending = useRef(false);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string | null>(null);
  useLayoutEffect(() => {
    generation.current++; pending.current = false; setBusy(false); setError(null);
    return () => {generation.current++;};
  }, [session]);
  const importFile = async (file: File) => {
    if (pending.current || session.snapshot().editing) return;
    pending.current = true; setBusy(true); setError(null);
    const request = ++generation.current;
    try {
      if (file.size > WORKBOOK_DELIMITED_TEXT_MAX_LENGTH) throw new DelimitedTextParseError("textLimit", 0);
      const text = await file.text();
      if (generation.current !== request) return;
      const delimiter = /\.tsv$/i.test(file.name) || file.type === "text/tab-separated-values" ? "\t" : ",";
      const rows = parseDelimitedText(text.replace(/^\uFEFF/, ""), {delimiter,
        maxLength: WORKBOOK_DELIMITED_TEXT_MAX_LENGTH, maxFields: WORKBOOK_DELIMITED_TEXT_MAX_FIELDS});
      const name = (file.name.split(/[\\/]/).pop() ?? "").replace(/\.(csv|tsv)$/i, "");
      const result = await session.importRows(name, rows);
      if (result.status === "rejected") throw new Error(result.message);
    } catch (cause) {
      if (generation.current === request) setError(cause instanceof DelimitedTextParseError
        ? t(cause.code === "unterminatedQuotedField" ? "toolbar.importDelimitedTextInvalid" : "toolbar.delimitedTextLimit")
        : t("toolbar.importDelimitedTextError"));
    } finally {
      if (generation.current === request) {pending.current = false; setBusy(false);}
    }
  };
  const exportFile = (kind: "csv" | "tsv") => {
    if (pending.current || session.snapshot().editing) return;
    try {
      const model = getWorkbookDelimitedTextExportReadModel(session.snapshot(), kind === "csv" ? "," : "\t");
      if (model.status !== "available") {
        setError(t(model.reason === "textLimit" || model.reason === "calculationLimit"
          ? "toolbar.delimitedTextLimit" : "toolbar.exportDelimitedTextError")); return;
      }
      const name = model.sheetName.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim() || "Sheet";
      const url = URL.createObjectURL(new Blob([model.text], {type: kind === "csv" ? "text/csv;charset=utf-8" : "text/tab-separated-values;charset=utf-8"}));
      const anchor = document.createElement("a");
      try {
        anchor.href = url; anchor.download = `${name}.${kind}`; anchor.style.display = "none";
        document.body.appendChild(anchor); anchor.click(); setError(null);
      } finally {anchor.remove(); URL.revokeObjectURL(url);}
    } catch {setError(t("toolbar.exportDelimitedTextError"));}
  };
  const disabled = !!snapshot.editing || busy;
  return {disabled, error, commands: [
    {id: "file-import-delimited", enabled: !disabled, run: () => input.current?.click()},
    {id: "file-export-csv", enabled: !disabled, run: () => exportFile("csv")},
    {id: "file-export-tsv", enabled: !disabled, run: () => exportFile("tsv")},
  ], fileInput: <input ref={input} type="file" accept=".csv,.tsv,text/csv,text/tab-separated-values" hidden
    data-testid="delimited-text-file-input" onChange={event => {
      const file = event.currentTarget.files?.[0]; event.currentTarget.value = "";
      if (file) void importFile(file);
    }} />};
}
export function WorkbookDelimitedTextControlsView({controls, displayLanguage}: {
  controls: ReturnType<typeof useWorkbookDelimitedTextControls>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  return <>{controls.fileInput}<DelimitedTextToolbarControls t={t} disabled={controls.disabled} importError={controls.error} commands={controls.commands} /></>;
}
export function WorkbookDelimitedTextControls({session, displayLanguage}: {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting}) {
  const controls = useWorkbookDelimitedTextControls(session, displayLanguage);
  return <WorkbookDelimitedTextControlsView controls={controls} displayLanguage={displayLanguage} />;
}
