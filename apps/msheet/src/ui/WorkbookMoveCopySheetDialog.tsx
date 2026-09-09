import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookMoveCopySheetReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

export function WorkbookMoveCopySheetDialog({session, sheetId, displayLanguage, onClose, onOutcome, onError}: {
  session: WorkbookSession; sheetId: string; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookMoveCopySheetReadModel(snapshot, sheetId), {t} = getUiStrings(displayLanguage);
  const [destination, setDestination] = useState(model?.defaultMoveCommand.beforeSheetId ?? "");
  const [copy, setCopy] = useState(!model?.canMove), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const root = useRef<HTMLFormElement>(null), select = useRef<HTMLSelectElement>(null);
  const pending = useRef(false), closed = useRef(false), mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: select,
    onClose: () => {if (!closed.current) {closed.current = true; onClose();}}});
  const position = model?.positions.find(position => (position.beforeSheetId ?? "") === destination);
  const effectiveCopy = !model?.canMove || copy;
  const submit = async () => {
    if (pending.current || closed.current || !position || snapshot.editing) return;
    pending.current = true; setBusy(true);
    try {
      const result = await session.execute(effectiveCopy ? position.copyCommand : position.moveCommand);
      if (!mounted.current || closed.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message); else closeAndRestoreFocus();
    } catch (error) {if (mounted.current && !closed.current) {setError(String(error)); onError(error);}}
    finally {pending.current = false; if (mounted.current && !closed.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <form ref={root} role="dialog" aria-modal="true" aria-label={t("sheet.moveCopyTitle")} className="w-full max-w-sm rounded-xl border border-gray-200 bg-white p-5 shadow-xl"
      onSubmit={event => {event.preventDefault(); void submit();}}>
      <h2 className="text-lg font-semibold">{t("sheet.moveCopyTitle")}</h2>
      {model ? <p className="my-3 text-sm">{t("sheet.moveCopyDescription", {name: model.sheetName})}</p> : null}
      <label className="block text-sm">{t("sheet.moveCopyPosition")}
        <select ref={select} aria-label={t("sheet.moveCopyPosition")} className="my-2 w-full rounded border border-gray-300 px-2 py-1" value={position ? destination : "missing"}
          disabled={busy || !model} onChange={event => {setDestination(event.target.value); setError(undefined);}}>
          {!position ? <option value="missing" disabled>{t("sheet.moveCopyFailed")}</option> : null}
          {model?.positions.map(position => <option key={position.beforeSheetId ?? ""} value={position.beforeSheetId ?? ""}>
            {position.beforeSheetName ? t("sheet.moveCopyBefore", {name: position.beforeSheetName}) : t("sheet.moveCopyEnd")}
          </option>)}
        </select>
      </label>
      <label className="my-3 flex items-center gap-2 text-sm"><input type="checkbox" checked={effectiveCopy} disabled={busy || !model?.canMove}
        onChange={event => {setCopy(event.target.checked); setError(undefined);}} />{t("sheet.createCopy")}</label>
      {error || !model ? <p role="alert" className="my-2 text-sm text-red-700">{error ?? t("sheet.moveCopyFailed")}</p> : null}
      <div className="flex justify-end gap-2">
        <button type="button" className="rounded bg-gray-100 px-3 py-2" onClick={closeAndRestoreFocus}>{t("sheet.cancel")}</button>
        <button type="submit" className="rounded bg-green-700 px-3 py-2 text-white disabled:opacity-40" disabled={busy || !position || !!snapshot.editing}>{t(effectiveCopy ? "sheet.copy" : "sheet.move")}</button>
      </div>
    </form>
  </div>;
}
