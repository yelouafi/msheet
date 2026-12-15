import {useRef} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

/** Confirmation captures its target, independent of later active-sheet changes. Closes on a backdrop press. */
export function WorkbookDeleteSheetDialog({session, target, displayLanguage, onClose, onOutcome, onError, onReturnFocus}: {
  session: WorkbookSession; target: {sheetId: string; name: string}; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; onReturnFocus?: () => void;
}) {
  const {t} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), cancel = useRef<HTMLButtonElement>(null), closed = useRef(false);
  const submission = useSessionSubmit({onError}), {busy, error, setError} = submission;
  const submit = async () => {
    if (closed.current) return;
    const result = await submission.run(async () => {
      const result = await session.execute({kind: "sheet.delete", sheetId: target.sheetId});
      onOutcome(result);
      return result;
    });
    if (!result || closed.current) return;
    if (result.status === "rejected") setError(result.message);
    else dialog.current?.close();
  };
  return <ModalDialog ref={dialog} title={t("sheet.deleteTitle")} dismissOnBackdrop initialFocusRef={cancel} busy={busy}
    onClose={() => {closed.current = true; onClose();}} onReturnFocus={onReturnFocus}
    footer={<>
      <Button ref={cancel} onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
      <Button variant="danger" disabled={busy} onClick={() => {void submit();}}>{t("sheet.delete")}</Button>
    </>}>
    <p className="my-3">{t("sheet.deleteConfirm", {name: target.name})}</p>
    {error ? <InlineError className="my-2">{error}</InlineError> : null}
  </ModalDialog>;
}
