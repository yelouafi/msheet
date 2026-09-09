import {useEffect, useId, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookRemoveDuplicatesReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {WorkbookDuplicateRemovalResult} from "@msheet/workbook-runtime";

/** Captured semantic source plus browser-owned drafts. Session validates the
 * captured revision again when this command reaches the front of its queue. */
export function WorkbookRemoveDuplicatesDialog({session, displayLanguage, onClose, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onClose(): void; returnFocusToGrid(): void;
}) {
  const [source] = useState(session.snapshot);
  const [draft, setDraft] = useState(() => getWorkbookRemoveDuplicatesReadModel(source).input);
  const model = getWorkbookRemoveDuplicatesReadModel(source, draft);
  const current = useSyncExternalStore(session.subscribe, session.snapshot);
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const [result, setResult] = useState<WorkbookDuplicateRemovalResult>();
  const {t} = getUiStrings(displayLanguage), titleId = useId(), first = useRef<HTMLInputElement>(null), submitButton = useRef<HTMLButtonElement>(null);
  const busy = useRef(false), mounted = useRef(true);
  const stale = current.workbook.revision !== source.workbook.revision;
  const close = () => {onClose(); returnFocusToGrid();};
  useEffect(() => {mounted.current = true; first.current?.focus(); return () => {mounted.current = false;};}, []);
  useEffect(() => {if (result) submitButton.current?.focus();}, [result]);
  const submit = async () => {
    if (busy.current || stale || !model.command) return;
    busy.current = true; setPending(true); setError(undefined);
    try {
      const outcome = await session.execute(model.command);
      if (!mounted.current) return;
      if (outcome.status === "rejected") setError(t(outcome.code === "staleRevision" ? "removeDuplicates.error.staleSource" : "removeDuplicates.error.structuredRange"));
      else setResult(outcome.duplicateRemovals?.[0]);
    } catch {if (mounted.current) setError(t("removeDuplicates.error.structuredRange"));}
    finally {busy.current = false; if (mounted.current) setPending(false);}
  };
  const problem = error ?? (stale ? t("removeDuplicates.error.staleSource") : model.errorCode ? t(`removeDuplicates.error.${model.errorCode}` as UiMessageKey) : undefined);
  return <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4" onMouseDown={event => {if (event.target === event.currentTarget && !pending) close();}}>
    <form role="dialog" aria-modal="true" aria-labelledby={titleId} data-testid="workbook-remove-duplicates-dialog"
      className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-xl"
      onKeyDown={event => {if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); if (!pending) close();}}}
      onSubmit={event => {event.preventDefault(); if (result) close(); else void submit();}}>
      <h2 id={titleId} className="text-lg font-semibold">{t("toolbar.removeDuplicates.title")}</h2>
      {result ? <p role="status" className="mt-4 text-sm">{t("removeDuplicates.result", {removed: result.removedRowCount, unique: result.uniqueRowCount})}</p> : <>
        <p className="mt-1 text-xs text-gray-500">{t("removeDuplicates.description", {range: model.sourceRangeLabel})}</p>
        <fieldset disabled={pending} className="mt-4">
          <label className="flex items-center gap-2 text-sm"><input ref={first} type="checkbox" checked={draft.hasHeaders} disabled={model.hasHeadersLocked}
            onChange={event => setDraft({...draft, hasHeaders: event.target.checked})} />{t("removeDuplicates.hasHeaders")}</label>
          <div className="my-3 flex items-center justify-between text-xs"><span>{t("toolbar.removeDuplicates.columns")}</span><div className="flex gap-2">
            <button type="button" onClick={() => setDraft({...draft, columnIndexes: model.columns.map(column => column.columnIndex)})}>{t("toolbar.removeDuplicates.selectAll")}</button>
            <button type="button" onClick={() => setDraft({...draft, columnIndexes: []})}>{t("toolbar.removeDuplicates.unselectAll")}</button>
          </div></div>
          <div className="max-h-56 overflow-auto rounded border border-gray-200 p-2">{model.columns.map(column => <label key={column.columnIndex} className="flex items-center gap-2 p-1 text-sm">
            <input type="checkbox" checked={draft.columnIndexes.includes(column.columnIndex)} onChange={event => setDraft({...draft, columnIndexes: event.target.checked
              ? [...draft.columnIndexes, column.columnIndex] : draft.columnIndexes.filter(index => index !== column.columnIndex)})} />
            {column.name ?? t("removeDuplicates.columnFallback", {column: column.columnLabel})}
          </label>)}</div>
        </fieldset>
        {problem ? <p role="alert" className="mt-3 text-xs text-red-700">{problem}</p> : null}
      </>}
      <div className="mt-5 flex justify-end gap-2">
        {!result ? <button type="button" disabled={pending} className="rounded px-3 py-1 text-sm" onClick={close}>{t("toolbar.removeDuplicates.cancel")}</button> : null}
        <button ref={submitButton} type="submit" disabled={!result && (pending || stale || !model.canApply)} className="rounded bg-green-700 px-3 py-1 text-sm text-white disabled:opacity-40">{t("toolbar.removeDuplicates.ok")}</button>
      </div>
    </form>
  </div>;
}
