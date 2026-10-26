import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookMoveCopySheetReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";

export function WorkbookMoveCopySheetDialog({session, sheetId, displayLanguage, onClose, onOutcome, onError, onReturnFocus}: {
  session: WorkbookSession; sheetId: string; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; onReturnFocus?: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookMoveCopySheetReadModel(snapshot, sheetId), {t} = getUiStrings(displayLanguage);
  const [destination, setDestination] = useState(model?.defaultMoveCommand.beforeSheetId ?? "");
  const [copy, setCopy] = useState(!model?.canMove), submission = useSessionSubmit({onError}), {busy, error, setError} = submission;
  const dialog = useRef<ModalDialogHandle>(null), select = useRef<HTMLSelectElement>(null), closed = useRef(false);
  const position = model?.positions.find(position => (position.beforeSheetId ?? "") === destination);
  const effectiveCopy = !model?.canMove || copy;
  const submit = async () => {
    if (closed.current || !position || snapshot.editing) return;
    const result = await submission.run(() => session.execute(effectiveCopy ? position.copyCommand : position.moveCommand));
    if (!result || closed.current) return;
    onOutcome(result);
    if (result.status === "rejected") setError(result.message); else dialog.current?.close();
  };
  return <ModalDialog ref={dialog} title={t("sheet.moveCopyTitle")} initialFocusRef={select} busy={busy}
    onClose={() => {closed.current = true; onClose();}} onReturnFocus={onReturnFocus} onSubmit={() => {void submit();}}
    footer={<>
      <Button onClick={() => dialog.current?.close()}>{t("sheet.cancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy || !position || !!snapshot.editing}>{t(effectiveCopy ? "sheet.copy" : "sheet.move")}</Button>
    </>}>
    {model ? <p className="my-3">{t("sheet.moveCopyDescription", {name: model.sheetName})}</p> : null}
    <Field label={t("sheet.moveCopyPosition")}>
      <Select ref={select} aria-label={t("sheet.moveCopyPosition")} value={position ? destination : "missing"} disabled={busy || !model}
        onChange={event => {setDestination(event.target.value); setError(undefined);}}>
        {!position ? <option value="missing" disabled>{t("sheet.moveCopyFailed")}</option> : null}
        {model?.positions.map(position => <option key={position.beforeSheetId ?? ""} value={position.beforeSheetId ?? ""}>
          {position.beforeSheetName ? t("sheet.moveCopyBefore", {name: position.beforeSheetName}) : t("sheet.moveCopyEnd")}
        </option>)}
      </Select>
    </Field>
    <Checkbox className="my-3" label={t("sheet.createCopy")} checked={effectiveCopy} disabled={busy || !model?.canMove}
      onChange={event => {setCopy(event.target.checked); setError(undefined);}} />
    {model && !model.canMove ? <p className="mb-3 text-caption text-fg-muted" data-testid="sheet-move-copy-only-copy">{t("sheet.moveCopyOnlyCopy")}</p> : null}
    {error || !model ? <InlineError className="my-2">{error ?? t("sheet.moveCopyFailed")}</InlineError> : null}
  </ModalDialog>;
}
