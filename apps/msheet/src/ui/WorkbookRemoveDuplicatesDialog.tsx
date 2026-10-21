import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookRemoveDuplicatesReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {WorkbookDuplicateRemovalResult} from "@msheet/workbook-runtime";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

/** Captured semantic source plus browser-owned drafts. Session validates the
 * captured revision again when this command reaches the front of its queue. */
export function WorkbookRemoveDuplicatesDialog({session, displayLanguage, onClose, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onClose(): void; returnFocusToGrid(): void;
}) {
  const [source] = useState(session.snapshot);
  const [draft, setDraft] = useState(() => getWorkbookRemoveDuplicatesReadModel(source).input);
  const model = getWorkbookRemoveDuplicatesReadModel(source, draft);
  const current = useSyncExternalStore(session.subscribe, session.snapshot);
  const {t} = getUiStrings(displayLanguage);
  const submission = useSessionSubmit({toError: () => t("removeDuplicates.error.structuredRange")}), {busy: pending, error} = submission;
  const [result, setResult] = useState<WorkbookDuplicateRemovalResult>();
  const dialog = useRef<ModalDialogHandle>(null), first = useRef<HTMLInputElement>(null), submitButton = useRef<HTMLButtonElement>(null);
  const stale = current.workbook.revision !== source.workbook.revision;
  useEffect(() => {if (result) submitButton.current?.focus();}, [result]);
  const submit = async () => {
    if (stale || !model.command) return;
    const command = model.command;
    const outcome = await submission.run(() => session.execute(command));
    if (!outcome) return;
    if (outcome.status === "rejected") submission.setError(t(outcome.code === "staleRevision" ? "removeDuplicates.error.staleSource" : "removeDuplicates.error.structuredRange"));
    else setResult(outcome.duplicateRemovals?.[0]);
  };
  const problem = error ?? (stale ? t("removeDuplicates.error.staleSource") : model.errorCode ? t(`removeDuplicates.error.${model.errorCode}` as UiMessageKey) : undefined);
  return <ModalDialog ref={dialog} testId="workbook-remove-duplicates-dialog" title={t("toolbar.removeDuplicates.title")}
    description={result ? undefined : t("removeDuplicates.description", {range: model.sourceRangeLabel})}
    busy={pending} dismissOnBackdrop={!!result}
    initialFocusRef={first} canClose={() => !submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid}
    onSubmit={() => {if (result) dialog.current?.close(); else void submit();}}
    footer={<>
      {!result ? <Button disabled={pending} onClick={() => dialog.current?.close()}>{t("toolbar.removeDuplicates.cancel")}</Button> : null}
      <Button ref={submitButton} type="submit" variant="primary" disabled={!result && (pending || stale || !model.canApply)}>{t("toolbar.removeDuplicates.ok")}</Button>
    </>}>
    {result ? <p role="status" className="mt-4 text-control">{t("removeDuplicates.result", {removed: result.removedRowCount, unique: result.uniqueRowCount})}</p> : <>
      <fieldset disabled={pending} className="mt-4">
        <Checkbox ref={first} label={t("removeDuplicates.hasHeaders")} checked={draft.hasHeaders} disabled={model.hasHeadersLocked}
          onChange={event => setDraft({...draft, hasHeaders: event.target.checked})} />
        <div className="my-3 flex items-center justify-between text-caption text-fg-secondary"><span>{t("toolbar.removeDuplicates.columns")}</span><div className="flex gap-2">
          <Button variant="ghost" size="sm" onClick={() => setDraft({...draft, columnIndexes: model.columns.map(column => column.columnIndex)})}>{t("toolbar.removeDuplicates.selectAll")}</Button>
          <Button variant="ghost" size="sm" onClick={() => setDraft({...draft, columnIndexes: []})}>{t("toolbar.removeDuplicates.unselectAll")}</Button>
        </div></div>
        <div className="flex max-h-56 flex-col gap-1 overflow-auto rounded-control border border-border p-2">{model.columns.map(column => <Checkbox key={column.columnIndex}
          label={column.name ?? t("removeDuplicates.columnFallback", {column: column.columnLabel})}
          checked={draft.columnIndexes.includes(column.columnIndex)} onChange={event => setDraft({...draft, columnIndexes: event.target.checked
            ? [...draft.columnIndexes, column.columnIndex] : draft.columnIndexes.filter(index => index !== column.columnIndex)})} />)}</div>
      </fieldset>
      {problem ? <InlineError className="mt-3">{problem}</InlineError> : null}
    </>}
  </ModalDialog>;
}
