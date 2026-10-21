import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {workbookOpenErrorMessage, workbookOpenRefusalReason} from "../workbook-open-error";
import {useEffect, useRef, useState} from "react";
import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";
import {WorkbookLibraryConflict} from "../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../browser-persistence/workbook-library-host";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useMountedRef} from "./use-mounted-ref";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {TextInput} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";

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
/** Workbooks stored in this browser. It closes by Close or Escape (not while an action runs) and returns focus to its opener. */
export function WorkbookLibraryDialog({library, displayLanguage, onClose, onNewWorkbook, onImport, onRetrySave}: {
  library: WorkbookLibraryControls; displayLanguage?: DisplayLanguageSetting; onClose(): void;
  onNewWorkbook(): Promise<void> | void; onImport(): void; onRetrySave?: () => void;
}) {
  const {t, language} = getUiStrings(displayLanguage);
  const [entries, setEntries] = useState<WorkbookLibraryEntry[]>([]), [loading, setLoading] = useState(true);
  const [openRefusal, setOpenRefusal] = useState<{name: string; failure: unknown}>();
  const [renameId, setRenameId] = useState<string>(), [draft, setDraft] = useState("");
  const [deleteId, setDeleteId] = useState<string>();
  const [discard, setDiscard] = useState(false);
  const mounted = useMountedRef(), dialog = useRef<ModalDialogHandle>(null), first = useRef<HTMLButtonElement>(null);
  const label = (entry: WorkbookLibraryEntry) => entry.name ?? entry.fileName?.replace(/\.(msheet|xlsx)$/i, "") ?? t("workbook.untitled");
  const problem = (failure: unknown) => failure instanceof WorkbookLibraryConflict ? t("library.conflict")
    : failure instanceof WorkbookLibrarySaveError ? t("library.saveFailed") : workbookOpenErrorMessage(failure, t, "feedback.operationFailed");
  const submission = useSessionSubmit({toError: problem}), {busy, error, setError} = submission;
  const refresh = async () => {const next = await library.list(); if (mounted.current) setEntries(next);};
  useEffect(() => {
    let cancelled = false;
    const load = () => {void library.list().then(next => {if (!cancelled) {setEntries(next); setLoading(false);}}).catch(failure => {if (!cancelled) {setError(problem(failure)); setLoading(false);}});};
    load(); window.addEventListener("focus", load);
    return () => {cancelled = true; window.removeEventListener("focus", load);};
  }, [library.activeId]);
  const run = async (handler: () => Promise<void> | void, openName?: string) => {
    if (submission.isBusy()) return;
    setOpenRefusal(undefined);
    // A failed open (other than a conflict or a save failure) is reported as a refusal banner; other failures as the error.
    await submission.run(async () => {
      try {await handler();}
      catch (failure) {
        if (openName === undefined || failure instanceof WorkbookLibraryConflict || failure instanceof WorkbookLibrarySaveError) throw failure;
        if (mounted.current) setOpenRefusal({name: openName, failure});
        return;
      }
      if (mounted.current) {setRenameId(undefined); setDeleteId(undefined); await refresh();}
    });
  };
  const close = () => dialog.current?.close();
  return <ModalDialog ref={dialog} testId="workbook-library" size="xl" busy={busy} title={t("library.title")} description={t("library.localHint")}
    initialFocusRef={first} canClose={() => !submission.isBusy()} onClose={onClose}
    headerAction={<Button ref={first} variant="ghost" disabled={busy} onClick={close}>{t("library.close")}</Button>}>
    <div className="my-4 flex gap-2">
      <Button variant="primary" disabled={busy || loading} onClick={() => void run(onNewWorkbook)}>{t("file.newWorkbook")}</Button>
      <Button disabled={busy} onClick={() => {close(); onImport();}}>{t("library.import")}</Button>
    </div>
    {openRefusal ? <WorkbookMessageBanner name={openRefusal.name} displayLanguage={displayLanguage}
      message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(openRefusal.failure, t)})}
      onDismiss={() => {setOpenRefusal(undefined); first.current?.focus();}} /> : null}
    {error ? <div role="alert" className="mb-3 rounded-control bg-danger-subtle p-3 text-control text-danger"><p>{error}</p>
      <div className="mt-2 flex flex-wrap gap-2">
        {onRetrySave ? <Button variant="ghost" size="sm" disabled={busy} onClick={() => {onRetrySave();}}>{t("library.retrySave")}</Button> : null}
        <Button variant="ghost" size="sm" disabled={busy} onClick={() => void run(() => library.saveAsNew())}>{t("library.saveAsNew")}</Button>
        <Button variant="ghost" size="sm" disabled={busy} onClick={() => setDiscard(true)}>{t("library.reloadSaved")}</Button>
      </div>
      {discard ? <div className="mt-3"><p>{t("library.discardConfirm")}</p><div className="mt-2 flex gap-2">
        <Button size="sm" disabled={busy} onClick={() => void run(() => library.reloadSaved())}>{t("library.reloadSaved")}</Button>
        <Button size="sm" disabled={busy} onClick={() => setDiscard(false)}>{t("library.cancel")}</Button>
      </div></div> : null}
    </div> : null}
    {loading ? <p className="text-control text-fg-muted">{t("library.loading")}</p> : <ul className="space-y-2">
      {entries.map(entry => <li key={entry.id} data-testid="library-entry" data-workbook-id={entry.id} className="rounded-control border border-border p-3">
        <div className="flex items-center justify-between gap-3"><span className="min-w-0 truncate font-medium" title={label(entry)}>{label(entry)}</span>
          {entry.id === library.activeId ? <span className="rounded-control bg-accent-subtle px-2 py-0.5 text-caption text-accent">{t("library.current")}</span> : null}
        </div>
        <p className="mt-1 text-caption text-fg-muted">{t("library.updated", {date: new Date(entry.updatedAt).toLocaleString(language)})}</p>
        {renameId === entry.id ? <form className="mt-3 flex gap-2" onSubmit={event => {event.preventDefault(); void run(() => library.rename(entry.id, draft));}}>
          <TextInput autoFocus aria-label={t("workbook.name")} className="flex-1" value={draft} disabled={busy} onChange={event => setDraft(event.target.value)} />
          <Button type="submit" variant="primary" size="sm" disabled={busy || !draft.trim()}>{t("library.saveName")}</Button>
          <Button variant="ghost" size="sm" disabled={busy} onClick={() => setRenameId(undefined)}>{t("library.cancel")}</Button>
        </form> : deleteId === entry.id ? <div className="mt-3 text-control"><p>{t("library.deleteConfirm", {name: label(entry)})}</p>
          <div className="mt-2 flex gap-2"><Button variant="danger" size="sm" disabled={busy} onClick={() => void run(() => library.remove(entry.id))}>{t("library.delete")}</Button>
            <Button size="sm" disabled={busy} onClick={() => setDeleteId(undefined)}>{t("library.cancel")}</Button></div>
        </div> : <div className="mt-3 flex flex-wrap gap-1">
          <Button variant="ghost" size="sm" disabled={busy || entry.id === library.activeId} onClick={() => void run(() => library.open(entry.id), label(entry))}>{t("library.open")}</Button>
          <Button variant="ghost" size="sm" disabled={busy} onClick={() => {setDeleteId(undefined); setDraft(label(entry)); setRenameId(entry.id);}}>{t("library.rename")}</Button>
          <Button variant="ghost" size="sm" disabled={busy} onClick={() => void run(() => library.duplicate(entry.id, t("library.copyName", {name: label(entry)})))}>{t("library.duplicate")}</Button>
          <Button variant="ghost" size="sm" disabled={busy} onClick={() => void run(() => library.download(entry.id))}>{t("library.download")}</Button>
          <Button variant="danger-subtle" size="sm" disabled={busy} onClick={() => {setRenameId(undefined); setDeleteId(entry.id);}}>{t("library.delete")}</Button>
        </div>}
      </li>)}
    </ul>}
  </ModalDialog>;
}
