import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useSyncExternalStore} from "react";
import {getWorkbookToolbarMergeReadModel, type WorkbookConfirmedMergeCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
import {useSurfaceModalHost} from "./surface-modal-host";

type Props = {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void};
/** Confirmation dialog: it closes on Escape, Cancel or a backdrop press, and its command was captured when it opened. */
export function WorkbookMergeConfirmation({session, displayLanguage, onOutcome, onError, command, onClose, onReturnFocus}: Omit<Props, "returnFocusToGrid"> & {
  command: WorkbookConfirmedMergeCommand; onClose: () => void; onReturnFocus?: () => void;
}) {
  const {t} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), cancel = useRef<HTMLButtonElement>(null), closed = useRef(false);
  const submission = useSessionSubmit({onError}), {busy, error, setError} = submission;
  const confirm = async () => {
    if (closed.current) return;
    const result = await submission.run(() => session.execute(command));
    if (!result || closed.current) return;
    onOutcome(result);
    if (result.status === "rejected") setError(result.message); else dialog.current?.close();
  };
  return <ModalDialog ref={dialog} title={t("menu.mergeCells")} dismissOnBackdrop initialFocusRef={cancel} busy={busy}
    onClose={() => {closed.current = true; onClose();}} onReturnFocus={onReturnFocus}
    footer={<>
      <Button ref={cancel} onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
      <Button variant="danger" disabled={busy} onClick={() => {void confirm();}}>{t("toolbar.merge.confirm")}</Button>
    </>}>
    <p className="my-3">{t("toolbar.merge.discardWarning")}</p>
    {error ? <InlineError className="my-2">{error}</InlineError> : null}
  </ModalDialog>;
}
export function WorkbookMergeControls(props: Props) {
  const {session, displayLanguage, onOutcome, onError, returnFocusToGrid} = props;
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarMergeReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const host = useSurfaceModalHost(), confirmation = host.modal?.id === "mergeConfirmation" && host.modal.args.origin === "toolbar" ? host.modal.args.command : null;
  const mounted = useMountedRef();
  const run = (option: Pick<typeof model.primary, "enabled" | "command" | "requiresDiscard" | "discardCommand">) => {
    if (!option.enabled || !option.command) return;
    if (option.requiresDiscard && option.discardCommand) {host.open({id: "mergeConfirmation", args: {command: option.discardCommand, origin: "toolbar"}}); return;}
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
    {confirmation ? <ToolbarFloatingContent><WorkbookMergeConfirmation session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError}
      command={confirmation} onClose={() => host.close("mergeConfirmation")} /></ToolbarFloatingContent> : null}
  </>;
}
