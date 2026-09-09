import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarMergeReadModel, type WorkbookConfirmedMergeCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

type Props = {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void};
function MergeConfirmation({session, displayLanguage, onOutcome, onError, command, onClose}: Props & {command: WorkbookConfirmedMergeCommand; onClose: () => void}) {
  const {t} = getUiStrings(displayLanguage), root = useRef<HTMLDivElement>(null), cancel = useRef<HTMLButtonElement>(null);
  const pending = useRef(false), closed = useRef(false), mounted = useRef(true);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: cancel,
    onClose: () => {if (!closed.current) {closed.current = true; onClose();}}});
  const confirm = async () => {
    if (pending.current || closed.current) return;
    pending.current = true; setBusy(true);
    try {
      const result = await session.execute(command);
      if (!mounted.current || closed.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message); else closeAndRestoreFocus();
    } catch (error) {if (mounted.current && !closed.current) {setError(String(error)); onError(error);}}
    finally {pending.current = false; if (mounted.current && !closed.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <div ref={root} role="dialog" aria-modal="true" aria-label={t("menu.mergeCells")} className="w-full max-w-sm rounded-xl border border-gray-200 bg-white p-5 shadow-xl">
      <h2 className="text-lg font-semibold">{t("menu.mergeCells")}</h2><p className="my-3 text-sm">{t("toolbar.merge.discardWarning")}</p>
      {error ? <p role="alert" className="my-2 text-sm text-red-700">{error}</p> : null}
      <div className="flex flex-wrap justify-end gap-2">
        <button ref={cancel} type="button" className="rounded bg-gray-100 px-3 py-2" onClick={closeAndRestoreFocus}>{t("sheet.cancel")}</button>
        <button type="button" className="rounded bg-red-600 px-3 py-2 text-white disabled:opacity-40" disabled={busy} onClick={() => {void confirm();}}>{t("toolbar.merge.confirm")}</button>
      </div>
    </div>
  </div>;
}
export function WorkbookMergeControls(props: Props) {
  const {session, displayLanguage, onOutcome, onError, returnFocusToGrid} = props;
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarMergeReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [confirmation, setConfirmation] = useState<WorkbookConfirmedMergeCommand | null>(null);
  const mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = (option: Pick<typeof model.primary, "enabled" | "command" | "requiresDiscard" | "discardCommand">) => {
    if (!option.enabled || !option.command) return;
    if (option.requiresDiscard && option.discardCommand) {setConfirmation(option.discardCommand); return;}
    void session.execute(option.command).then(result => {if (mounted.current) onOutcome(result);}).catch(error => {if (mounted.current) onError(error);});
    returnFocusToGrid();
  };
  return <>
    <button type="button" className="rounded px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={!model.primary.enabled}
      aria-pressed={model.primary.active} onClick={() => run(model.primary)}>{t(model.primary.active ? "toolbar.merge.splitSelection" : "menu.mergeCells")}</button>
    <select aria-label={t("toolbar.merge.options")} value="" disabled={!model.options.some(option => option.enabled)} className="w-32 rounded border border-gray-200 p-1 text-sm disabled:opacity-40"
      onChange={event => {const option = model.options.find(option => option.mode === event.target.value); if (option) run(option);}}>
      <option value="" disabled>{t("toolbar.merge.options")}</option>
      {model.options.map(option => <option key={option.mode} value={option.mode} disabled={!option.enabled}>{t(`toolbar.merge.${option.mode}`)}</option>)}
    </select>
    {confirmation ? <MergeConfirmation {...props} command={confirmation} onClose={() => setConfirmation(null)} /> : null}
  </>;
}
