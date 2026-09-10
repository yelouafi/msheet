import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookCreateTableReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

export function WorkbookCreateTableControls({session, displayLanguage, onError, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCreateTableReadModel(snapshot);
  const [open, setOpen] = useState(false), {t} = getUiStrings(displayLanguage);
  return <>
    <button type="button" className="rounded px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={!model.enabled}
      onClick={() => setOpen(true)}>{t("toolbar.createTable")}</button>
    {open ? <ToolbarFloatingContent><WorkbookCreateTableDialog session={session} displayLanguage={displayLanguage} onError={onError} returnFocusToGrid={returnFocusToGrid} onClose={() => setOpen(false)} /></ToolbarFloatingContent> : null}
  </>;
}

export function WorkbookCreateTableDialog({session, displayLanguage, onError, returnFocusToGrid, onClose}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void; returnFocusToGrid: () => void; onClose: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCreateTableReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [reference, setReference] = useState(model.initialRangeLabel), [hasHeaders, setHasHeaders] = useState(model.hasHeaders);
  const [error, setError] = useState<UiMessageKey>(), [busy, setBusy] = useState(false);
  const root = useRef<HTMLFormElement>(null), input = useRef<HTMLInputElement>(null), pending = useRef(false), closed = useRef(false), mounted = useMountedRef();
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: input, onInitialFocus: () => input.current?.select(),
    onClose: () => {if (!closed.current) {closed.current = true; onClose();}}, onReturnFocus: returnFocusToGrid});
  const submit = async () => {
    if (pending.current || closed.current || !model.enabled) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.createTableFromReference(reference, hasHeaders);
      if (!mounted.current || closed.current) return;
      if (result.ok) closeAndRestoreFocus();
      else setError(result.code === "calculationLimit" ? "goTo.calculationLimit" : result.code === "empty" ? "createTable.empty" : result.code === "invalidTableRange" ? "createTable.invalidTableRange" : "createTable.invalidReference");
    } catch (error) {if (mounted.current && !closed.current) {setError("createTable.invalidTableRange"); onError(error);}}
    finally {pending.current = false; if (mounted.current && !closed.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <form ref={root} role="dialog" aria-modal="true" aria-label={t("createTable.dialogLabel")} className="w-full max-w-sm rounded-xl border border-gray-200 bg-white p-5 shadow-xl"
      onSubmit={event => {event.preventDefault(); void submit();}}>
      <h2 className="text-lg font-semibold">{t("createTable.title")}</h2>
      <label className="mt-4 block text-sm">{t("createTable.rangeQuestion")}<input ref={input} data-testid="workbook-create-table-range" className="mt-2 w-full rounded border border-gray-300 px-3 py-2"
        value={reference} disabled={busy} aria-invalid={Boolean(error)} onChange={event => {setReference(event.target.value); setError(undefined);}} /></label>
      <button type="button" className="my-2 text-sm text-blue-700 disabled:opacity-40" disabled={busy || !model.enabled} onClick={() => {setReference(model.initialRangeLabel); setError(undefined);}}>{t("createTable.useCurrentSelection")}</button>
      <label className="flex items-center gap-2 text-sm"><input type="checkbox" checked={hasHeaders} disabled={busy} onChange={event => setHasHeaders(event.target.checked)} />{t("createTable.hasHeaders")}</label>
      {error ? <p role="alert" className="my-2 text-sm text-red-700">{t(error)}</p> : null}
      <div className="mt-4 flex justify-end gap-2">
        <button type="button" className="rounded bg-gray-100 px-3 py-2" onClick={closeAndRestoreFocus}>{t("createTable.cancel")}</button>
        <button type="submit" className="rounded bg-green-700 px-3 py-2 text-white disabled:opacity-40" disabled={busy || !model.enabled}>{t("createTable.ok")}</button>
      </div>
    </form>
  </div>;
}
