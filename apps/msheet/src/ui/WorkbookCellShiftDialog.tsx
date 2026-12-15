import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useMemo, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookCellShiftDialogReadModel, type WorkbookCellShiftDialogOptionId, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {RadioGroup} from "./kit/RadioGroup";
import {useSessionSubmit} from "./kit/use-session-submit";

const labels = {right: "cellShift.shiftRight", down: "cellShift.shiftDown", left: "cellShift.shiftLeft", up: "cellShift.shiftUp",
  entireRow: "cellShift.entireRow", entireColumn: "cellShift.entireColumn"} as const;
export function WorkbookCellShiftDialog({session, mode, displayLanguage, onClose, returnFocusToGrid, onOutcome, onError}: {
  session: WorkbookSession; mode: "insert" | "delete"; displayLanguage?: DisplayLanguageSetting;
  onClose: () => void; returnFocusToGrid: () => void; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookCellShiftDialogReadModel(snapshot, mode);
  const [draft, setDraft] = useState<WorkbookCellShiftDialogOptionId>(), submission = useSessionSubmit({onError});
  const [preparationError, setPreparationError] = useState<string>();
  const selected = draft ?? model.defaultOptionId, {t} = getUiStrings(displayLanguage), title = t(mode === "insert" ? "cellShift.insertTitle" : "cellShift.deleteTitle");
  const dialog = useRef<ModalDialogHandle>(null), root = useRef<HTMLDivElement>(null), mounted = useMountedRef(), closed = useRef(false);
  const prepare = () => {void session.requestCellShiftAvailability().catch(failure => {
    if (mounted.current && !closed.current) {setPreparationError(String(failure)); onError(failure);}
  });};
  useEffect(() => {
    if (model.preparation.canCheck && model.preparation.status === "unchecked") prepare();
  }, [session, snapshot, model.preparation.canCheck, model.preparation.status]);
  const submit = async () => {
    const option = getWorkbookCellShiftDialogReadModel(session.snapshot(), mode).options.find(option => option.id === selected);
    if (closed.current || !option?.enabled) return;
    setPreparationError(undefined);
    const result = await submission.run(() => session.execute(option.command));
    if (!result || closed.current) return;
    onOutcome(result);
    if (result.status === "rejected") submission.setError(result.message);
    else dialog.current?.close();
  };
  const busy = submission.busy, error = submission.error ?? preparationError;
  // The default option takes the initial focus, as the radio group's tab stop.
  const defaultOption = useMemo(() => ({get current() {return root.current?.querySelector<HTMLInputElement>(`input[value="${model.defaultOptionId}"]`) ?? null;}}), [model.defaultOptionId]);
  return <ModalDialog ref={dialog} title={title} description={t("cellShift.appliesTo", {range: model.rangeLabel})} size="sm" busy={busy}
    initialFocusRef={defaultOption}
    canClose={() => !submission.isBusy()} onClose={() => {closed.current = true; onClose();}} onReturnFocus={returnFocusToGrid}
    onSubmit={() => {void submit();}}
    footer={<>
      <Button disabled={busy} onClick={() => dialog.current?.close()}>{t("cellShift.cancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy || !model.options.find(option => option.id === selected)?.enabled}>{t(mode === "insert" ? "cellShift.insert" : "cellShift.delete")}</Button>
    </>}>
    <div ref={root} className="my-3">
      {model.preparation.status !== "ready" && model.preparation.canCheck ? <p role="status" className="mb-2 text-control">{t("cellShift.checking")}</p> : null}
      <RadioGroup legend={<span className="sr-only">{t("cellShift.chooseShift")}</span>} name="workbook-cell-shift" value={selected}
        options={model.options.map(option => ({value: option.id, label: t(labels[option.id]), disabled: busy || !option.enabled}))} onChange={setDraft} />
      {model.preparation.retryable ? <Button size="sm" className="mt-2" disabled={busy} onClick={prepare}>{t("cellShift.retry")}</Button> : null}
      {error ? <InlineError className="mt-2">{error}</InlineError> : null}
    </div>
  </ModalDialog>;
}
