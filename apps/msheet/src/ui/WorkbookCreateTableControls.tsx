import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookCreateTableReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {useSessionSubmit} from "./kit/use-session-submit";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField} from "./controls/use-reference-pick-field";
import {useModalPickCollapse} from "./surface-modal-host";


export function WorkbookCreateTableDialog({session, displayLanguage, onError, returnFocusToGrid, onClose}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void; returnFocusToGrid: () => void; onClose: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCreateTableReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [reference, setReference] = useState(model.initialRangeLabel), [hasHeaders, setHasHeaders] = useState(model.hasHeaders);
  // The table is created on the sheet the dialog opened on: its range field picks there only.
  const [ownerSheetId] = useState(model.sheetId);
  const submission = useSessionSubmit<UiMessageKey>({toError: () => "createTable.invalidTableRange", onError}), {busy, error, setError} = submission;
  const dialog = useRef<ModalDialogHandle>(null), input = useRef<HTMLInputElement>(null), closed = useRef(false);
  const pick = useReferencePickField({picker: session, targetId: "createTable:range", mode: "range", allowMultiple: false, sheetPolicy: "owner",
    ownerSheetId, style: "fixed", isTopmost: () => dialog.current?.isTopmost() ?? true, onCommit: result => {setReference(result.value); setError(undefined);}});
  const collapsed = useModalPickCollapse("createTable", pick.picking);
  const submit = async () => {
    if (closed.current || !model.enabled) return;
    const result = await submission.run(() => session.createTableFromReference(reference, hasHeaders, ownerSheetId));
    if (!result || closed.current) return;
    if (result.ok) dialog.current?.close();
    else setError(result.code === "wholeAxisUnsupported" ? "referenceField.wholeAxisUnsupported" : result.code === "calculationLimit" ? "goTo.calculationLimit" : result.code === "empty" ? "createTable.empty" : result.code === "otherSheet" ? "createTable.otherSheet" : result.code === "invalidTableRange" ? "createTable.invalidTableRange" : "createTable.invalidReference");
  };
  return <ModalDialog ref={dialog} title={t("createTable.title")} initialFocusRef={input} onInitialFocus={() => input.current?.select()} collapsed={collapsed}
    onClose={() => {closed.current = true; onClose();}} onReturnFocus={returnFocusToGrid} onSubmit={() => {if (!pick.picking) void submit();}}
    footer={<>
      <Button onClick={() => dialog.current?.close()}>{t("createTable.cancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy || !model.enabled}>{t("createTable.ok")}</Button>
    </>}>
    <ReferenceField pick={pick} className="mt-4" inputRef={input} inputTestId="workbook-create-table-range" label={t("createTable.rangeQuestion")}
      value={reference} disabled={busy} readOnly={pick.picking} errorMessage={error ? t(error) : undefined} invalid={Boolean(error)}
      pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")}
      onValueChange={value => {setReference(value); setError(undefined);}} />
    {collapsed ? null : <Checkbox className="mt-3" label={t("createTable.hasHeaders")} checked={hasHeaders} disabled={busy} onChange={event => setHasHeaders(event.target.checked)} />}
  </ModalDialog>;
}
