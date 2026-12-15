import {useRef} from "react";
import {type WorkbookConfirmedMergeCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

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
