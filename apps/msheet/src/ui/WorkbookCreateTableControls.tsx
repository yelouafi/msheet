import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookCreateTableReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {TextInput} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";
import {useSurfaceModalHost} from "./surface-modal-host";

export function WorkbookCreateTableControls({session, displayLanguage, onError, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCreateTableReadModel(snapshot);
  const host = useSurfaceModalHost(), {t} = getUiStrings(displayLanguage);
  return <>
    <button type="button" className="rounded px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" disabled={!model.enabled}
      onClick={() => host.open({id: "createTable"})}>{t("toolbar.createTable")}</button>
    {host.modal?.id === "createTable" && host.standalone ? <ToolbarFloatingContent><WorkbookCreateTableDialog session={session} displayLanguage={displayLanguage}
      onError={onError} returnFocusToGrid={returnFocusToGrid} onClose={() => host.close("createTable")} /></ToolbarFloatingContent> : null}
  </>;
}

export function WorkbookCreateTableDialog({session, displayLanguage, onError, returnFocusToGrid, onClose}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void; returnFocusToGrid: () => void; onClose: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCreateTableReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [reference, setReference] = useState(model.initialRangeLabel), [hasHeaders, setHasHeaders] = useState(model.hasHeaders);
  const submission = useSessionSubmit<UiMessageKey>({toError: () => "createTable.invalidTableRange", onError}), {busy, error, setError} = submission;
  const dialog = useRef<ModalDialogHandle>(null), input = useRef<HTMLInputElement>(null), closed = useRef(false);
  const submit = async () => {
    if (closed.current || !model.enabled) return;
    const result = await submission.run(() => session.createTableFromReference(reference, hasHeaders));
    if (!result || closed.current) return;
    if (result.ok) dialog.current?.close();
    else setError(result.code === "calculationLimit" ? "goTo.calculationLimit" : result.code === "empty" ? "createTable.empty" : result.code === "invalidTableRange" ? "createTable.invalidTableRange" : "createTable.invalidReference");
  };
  return <ModalDialog ref={dialog} title={t("createTable.title")} initialFocusRef={input} onInitialFocus={() => input.current?.select()}
    onClose={() => {closed.current = true; onClose();}} onReturnFocus={returnFocusToGrid} onSubmit={() => {void submit();}}
    footer={<>
      <Button onClick={() => dialog.current?.close()}>{t("createTable.cancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy || !model.enabled}>{t("createTable.ok")}</Button>
    </>}>
    <Field className="mt-4" label={t("createTable.rangeQuestion")} error={error ? t(error) : undefined}>
      <TextInput ref={input} data-testid="workbook-create-table-range" value={reference} disabled={busy}
        onChange={event => {setReference(event.target.value); setError(undefined);}} />
    </Field>
    <Button variant="ghost" size="sm" className="my-2" disabled={busy || !model.enabled} onClick={() => {setReference(model.initialRangeLabel); setError(undefined);}}>{t("createTable.useCurrentSelection")}</Button>
    <Checkbox label={t("createTable.hasHeaders")} checked={hasHeaders} disabled={busy} onChange={event => setHasHeaders(event.target.checked)} />
  </ModalDialog>;
}
