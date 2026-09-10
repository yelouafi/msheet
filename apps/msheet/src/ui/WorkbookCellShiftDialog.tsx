import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookCellShiftDialogReadModel, type WorkbookCellShiftDialogOptionId, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

const labels = {right: "cellShift.shiftRight", down: "cellShift.shiftDown", left: "cellShift.shiftLeft", up: "cellShift.shiftUp",
  entireRow: "cellShift.entireRow", entireColumn: "cellShift.entireColumn"} as const;
export function WorkbookCellShiftDialog({session, mode, displayLanguage, onClose, returnFocusToGrid, onOutcome, onError}: {
  session: WorkbookSession; mode: "insert" | "delete"; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; returnFocusToGrid: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCellShiftDialogReadModel(snapshot, mode);
  const [draft, setDraft] = useState<WorkbookCellShiftDialogOptionId>(), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const selected = draft ?? model.defaultOptionId, {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLFormElement>(null), first = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef(), closed = useRef(false);
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: first,
    onClose: () => {if (!pending.current) {closed.current = true; onClose();}}, onReturnFocus: () => {if (closed.current) returnFocusToGrid();}});
  const prepare = () => {void session.requestCellShiftAvailability().catch(failure => {
    if (mounted.current && !closed.current) {setError(String(failure)); onError(failure);}
  });};
  useEffect(() => {
    if (model.preparation.canCheck && model.preparation.status === "unchecked") prepare();
  }, [session, snapshot, model.preparation.canCheck, model.preparation.status]);
  const submit = async () => {
    const option = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).options.find(option => option.id === selected);
    if (pending.current || closed.current || !option?.enabled) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.execute(option.command);
      if (!mounted.current || closed.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message);
      else {pending.current = false; closeAndRestoreFocus();}
    } catch (failure) {if (mounted.current && !closed.current) {setError(String(failure)); onError(failure);}}
    finally {pending.current = false; if (mounted.current && !closed.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <form ref={root} role="dialog" aria-modal="true" aria-label={t(mode === "insert" ? "cellShift.insertTitle" : "cellShift.deleteTitle")}
      className="w-full max-w-xs rounded-xl border border-gray-200 bg-white p-4 shadow-xl" onSubmit={event => {event.preventDefault(); void submit();}}>
      <h2 className="text-lg font-semibold">{t(mode === "insert" ? "cellShift.insertTitle" : "cellShift.deleteTitle")}</h2>
      <p className="mt-1 text-sm text-gray-500">{model.rangeLabel}</p>
      {model.preparation.status !== "ready" && model.preparation.canCheck ? <p role="status" className="mt-2 text-sm">{t("cellShift.checking")}</p> : null}
      <fieldset className="my-3 rounded border border-gray-200"><legend className="sr-only">{t("cellShift.chooseShift")}</legend>
        {model.options.map(option => <label key={option.id} className="flex min-h-10 items-center gap-2 px-3 text-sm">
          <input ref={option.id === model.defaultOptionId ? first : undefined} type="radio" name="workbook-cell-shift" value={option.id}
            checked={selected === option.id} disabled={busy || !option.enabled} onChange={() => setDraft(option.id)} />{t(labels[option.id])}
        </label>)}
      </fieldset>
      {model.preparation.retryable ? <button type="button" disabled={busy} onClick={prepare}>{t("cellShift.retry")}</button> : null}
      {error ? <p role="alert" className="my-2 text-sm text-red-700">{error}</p> : null}
      <div className="flex justify-end gap-2"><button type="button" disabled={busy} onClick={closeAndRestoreFocus} className="rounded bg-gray-100 px-3 py-2">{t("cellShift.cancel")}</button>
        <button type="submit" disabled={busy || !model.options.find(option => option.id === selected)?.enabled} className="rounded bg-green-700 px-3 py-2 text-white disabled:opacity-40">{t(mode === "insert" ? "cellShift.insert" : "cellShift.delete")}</button>
      </div>
    </form>
  </div>;
}
