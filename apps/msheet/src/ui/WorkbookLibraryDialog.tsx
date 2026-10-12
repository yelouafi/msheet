import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {workbookOpenErrorMessage, workbookOpenRefusalReason} from "../workbook-open-error";
import {useEffect, useRef, useState} from "react";
import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";
import {WorkbookLibraryConflict} from "../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../browser-persistence/workbook-library-host";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";
import {useMountedRef} from "./use-mounted-ref";

export interface WorkbookLibraryControls {
  activeId: string;
  list(): Promise<WorkbookLibraryEntry[]>;
  open(id: string): Promise<void>;
  rename(id: string, name: string): Promise<void>;
  duplicate(id: string, name: string): Promise<void>;
  remove(id: string): Promise<void>;
  download(id: string): Promise<void>;
  reloadSaved(): Promise<void>;
  saveAsNew(): Promise<void>;
}
export function WorkbookLibraryDialog({library, displayLanguage, onClose, onNewWorkbook, onImport, onRetrySave}: {
  library: WorkbookLibraryControls; displayLanguage?: DisplayLanguageSetting; onClose(): void;
  onNewWorkbook(): Promise<void> | void; onImport(): void; onRetrySave?: () => void;
}) {
  const {t, language} = getUiStrings(displayLanguage);
  const [entries, setEntries] = useState<WorkbookLibraryEntry[]>([]), [loading, setLoading] = useState(true);
  const [openRefusal, setOpenRefusal] = useState<{name: string; failure: unknown}>();
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const [renameId, setRenameId] = useState<string>(), [draft, setDraft] = useState("");
  const [deleteId, setDeleteId] = useState<string>();
  const [discard, setDiscard] = useState(false);
  const pending = useRef(false), mounted = useMountedRef(), root = useRef<HTMLDivElement>(null), first = useRef<HTMLButtonElement>(null);
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: first, onClose: () => {if (!pending.current) onClose();}});
  const label = (entry: WorkbookLibraryEntry) => entry.name ?? entry.fileName?.replace(/\.(msheet|xlsx)$/i, "") ?? t("workbook.untitled");
  const problem = (failure: unknown) => failure instanceof WorkbookLibraryConflict ? t("library.conflict")
    : failure instanceof WorkbookLibrarySaveError ? t("library.saveFailed") : workbookOpenErrorMessage(failure, t, "feedback.operationFailed");
  const refresh = async () => {const next = await library.list(); if (mounted.current) setEntries(next);};
  useEffect(() => {
    let cancelled = false;
    const load = () => {void library.list().then(next => {if (!cancelled) {setEntries(next); setLoading(false);}}).catch(failure => {if (!cancelled) {setError(problem(failure)); setLoading(false);}});};
    load(); window.addEventListener("focus", load);
    return () => {cancelled = true; window.removeEventListener("focus", load);};
  }, [library.activeId]);
  const run = async (handler: () => Promise<void> | void, openName?: string) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); setError(undefined); setOpenRefusal(undefined);
    try {await handler(); if (mounted.current) {setRenameId(undefined); setDeleteId(undefined); await refresh();}}
    catch (failure) {if (mounted.current) {
      if (openName !== undefined && !(failure instanceof WorkbookLibraryConflict) && !(failure instanceof WorkbookLibrarySaveError)) setOpenRefusal({name: openName, failure});
      else setError(problem(failure));
    }}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <div ref={root} role="dialog" aria-modal="true" aria-label={t("library.title")} data-testid="workbook-library"
      className="flex max-h-[85vh] w-full max-w-2xl flex-col rounded-xl border border-gray-200 bg-white p-5 shadow-xl">
      <div className="flex items-start justify-between gap-4">
        <div><h2 className="text-lg font-semibold">{t("library.title")}</h2><p className="mt-1 text-sm text-gray-500">{t("library.localHint")}</p></div>
        <button ref={first} type="button" className="rounded px-3 py-1 text-sm hover:bg-gray-100" disabled={busy} onClick={closeAndRestoreFocus}>{t("library.close")}</button>
      </div>
      <div className="my-4 flex gap-2">
        <button type="button" className="rounded bg-green-700 px-3 py-2 text-sm text-white disabled:opacity-40" disabled={busy || loading} onClick={() => void run(onNewWorkbook)}>{t("file.newWorkbook")}</button>
        <button type="button" className="rounded border border-gray-200 px-3 py-2 text-sm hover:bg-gray-50" disabled={busy} onClick={() => {closeAndRestoreFocus(); onImport();}}>{t("library.import")}</button>
      </div>
      {openRefusal ? <WorkbookMessageBanner name={openRefusal.name} displayLanguage={displayLanguage}
        message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(openRefusal.failure, t)})}
        onDismiss={() => {setOpenRefusal(undefined); first.current?.focus();}} /> : null}
      {error ? <div role="alert" className="mb-3 rounded bg-red-50 p-3 text-sm text-red-700"><p>{error}</p>
        {onRetrySave ? <button type="button" className="mt-2 underline" disabled={busy} onClick={() => {onRetrySave();}}>{t("library.retrySave")}</button> : null}
        <button type="button" className="ml-3 mt-2 underline" disabled={busy} onClick={() => void run(() => library.saveAsNew())}>{t("library.saveAsNew")}</button>
        <button type="button" className="ml-3 mt-2 underline" disabled={busy} onClick={() => setDiscard(true)}>{t("library.reloadSaved")}</button>
        {discard ? <div className="mt-3"><p>{t("library.discardConfirm")}</p><div className="mt-2 flex gap-3">
          <button type="button" disabled={busy} onClick={() => void run(() => library.reloadSaved())}>{t("library.reloadSaved")}</button>
          <button type="button" disabled={busy} onClick={() => setDiscard(false)}>{t("library.cancel")}</button>
        </div></div> : null}
      </div> : null}
      {loading ? <p className="text-sm text-gray-500">{t("library.loading")}</p> : <ul className="min-h-0 space-y-2 overflow-y-auto">
        {entries.map(entry => <li key={entry.id} data-testid="library-entry" data-workbook-id={entry.id} className="rounded-lg border border-gray-200 p-3">
          <div className="flex items-center justify-between gap-3"><span className="min-w-0 truncate font-medium" title={label(entry)}>{label(entry)}</span>
            {entry.id === library.activeId ? <span className="rounded bg-green-50 px-2 py-0.5 text-xs text-green-800">{t("library.current")}</span> : null}
          </div>
          <p className="mt-1 text-xs text-gray-500">{t("library.updated", {date: new Date(entry.updatedAt).toLocaleString(language)})}</p>
          {renameId === entry.id ? <form className="mt-3 flex gap-2" onSubmit={event => {event.preventDefault(); void run(() => library.rename(entry.id, draft));}}>
            <input autoFocus aria-label={t("workbook.name")} className="min-w-0 flex-1 rounded border border-gray-300 px-2 py-1 text-sm" value={draft} disabled={busy} onChange={event => setDraft(event.target.value)} />
            <button type="submit" className="rounded bg-green-700 px-3 py-1 text-sm text-white disabled:opacity-40" disabled={busy || !draft.trim()}>{t("library.saveName")}</button>
            <button type="button" disabled={busy} className="px-2 text-sm" onClick={() => setRenameId(undefined)}>{t("library.cancel")}</button>
          </form> : deleteId === entry.id ? <div className="mt-3 text-sm"><p>{t("library.deleteConfirm", {name: label(entry)})}</p>
            <div className="mt-2 flex gap-3"><button type="button" className="rounded bg-red-700 px-3 py-1 text-white" disabled={busy} onClick={() => void run(() => library.remove(entry.id))}>{t("library.delete")}</button>
              <button type="button" disabled={busy} onClick={() => setDeleteId(undefined)}>{t("library.cancel")}</button></div>
          </div> : <div className="mt-3 flex flex-wrap gap-1">
            <button type="button" disabled={busy || entry.id === library.activeId} className="rounded px-2 py-1 text-sm text-green-800 hover:bg-green-50 disabled:opacity-40" onClick={() => void run(() => library.open(entry.id), label(entry))}>{t("library.open")}</button>
            <button type="button" disabled={busy} className="rounded px-2 py-1 text-sm hover:bg-gray-100" onClick={() => {setDeleteId(undefined); setDraft(label(entry)); setRenameId(entry.id);}}>{t("library.rename")}</button>
            <button type="button" disabled={busy} className="rounded px-2 py-1 text-sm hover:bg-gray-100" onClick={() => void run(() => library.duplicate(entry.id, t("library.copyName", {name: label(entry)})))}>{t("library.duplicate")}</button>
            <button type="button" disabled={busy} className="rounded px-2 py-1 text-sm hover:bg-gray-100" onClick={() => void run(() => library.download(entry.id))}>{t("library.download")}</button>
            <button type="button" disabled={busy} className="rounded px-2 py-1 text-sm text-red-700 hover:bg-red-50" onClick={() => {setRenameId(undefined); setDeleteId(entry.id);}}>{t("library.delete")}</button>
          </div>}
        </li>)}
      </ul>}
    </div>
  </div>;
}
