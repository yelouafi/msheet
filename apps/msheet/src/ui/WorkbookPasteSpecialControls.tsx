import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookPasteSpecialReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
type Options = Parameters<WorkbookSession["pasteSpecial"]>[0];
type Props = {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void;
  onError: (error: unknown) => void; returnFocusToGrid: () => void};
const modeLabels = {values: "toolbar.pasteSpecial.values", formula: "toolbar.pasteSpecial.formulas", formats: "toolbar.pasteSpecial.formats",
  validation: "toolbar.pasteSpecial.validation", "column-width": "toolbar.pasteSpecial.columnWidths"} as const satisfies Record<Options["mode"], UiMessageKey>;

export function WorkbookPasteSpecialDialog({session, displayLanguage, onOutcome, onError, returnFocusToGrid, onClose}: Props & {onClose: () => void}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const [draft, setDraft] = useState<Options>({mode: "values", operation: "none", transpose: false, skipBlanks: false});
  const model = getWorkbookPasteSpecialReadModel(snapshot, draft), {t} = getUiStrings(displayLanguage);
  const submission = useSessionSubmit({onError}), {busy, error, setError} = submission;
  const dialog = useRef<ModalDialogHandle>(null), first = useRef<HTMLInputElement>(null);
  const update = (patch: Partial<Options>) => {setDraft({...model.options, ...patch}); setError(undefined);};
  const submit = async () => {
    if (!model.enabled) return;
    const result = await submission.run(() => session.execute(model.command));
    if (!result) return;
    onOutcome(result);
    if (result.status === "rejected") setError(result.message);
    else dialog.current?.close();
  };
  const fieldset = "rounded-popover border border-border p-2";
  return <ModalDialog ref={dialog} testId="workbook-paste-special-dialog" title={t("pasteSpecial.title")} size="lg" busy={busy}
    description={model.rangeSummary ? t("pasteSpecial.rangeSummary", model.rangeSummary) : undefined}
    initialFocusRef={first} canClose={() => !submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid} onSubmit={() => {void submit();}}
    footer={<>
      <Button disabled={busy} onClick={() => dialog.current?.close()}>{t("pasteSpecial.cancel")}</Button>
      <Button type="submit" variant="primary" data-testid="workbook-paste-special-apply" disabled={busy || !model.enabled}>{t("pasteSpecial.apply")}</Button>
    </>}>
    <div className="mt-4 grid grid-cols-2 gap-4">
      <fieldset disabled={busy} className={fieldset}>
        <legend className="px-1 text-control">{t("pasteSpecial.pasteType")}</legend>
        {model.pasteTypeOptions.map((option, index) => <label key={option.mode} className="flex min-h-9 items-center gap-2 text-control">
          <input ref={index === 0 ? first : undefined} type="radio" name="workbook-paste-mode" data-testid={`workbook-paste-mode-${option.mode}`} className="accent-accent"
            checked={model.options.mode === option.mode} disabled={!option.enabled} onChange={() => update({mode: option.mode})} />{t(modeLabels[option.mode])}
        </label>)}
      </fieldset>
      <fieldset disabled={busy} className={fieldset}>
        <legend className="px-1 text-control">{t("pasteSpecial.operation")}</legend>
        {model.operationOptions.map(option => <label key={option.operation} className="flex min-h-9 items-center gap-2 text-control">
          <input type="radio" name="workbook-paste-operation" data-testid={`workbook-paste-operation-${option.operation}`} className="accent-accent"
            checked={model.options.operation === option.operation} disabled={!option.enabled} onChange={() => update({operation: option.operation})} />{t(`pasteSpecial.operation.${option.operation}`)}
        </label>)}
      </fieldset>
    </div>
    <div className="mt-4 flex gap-4">
      <Checkbox data-testid="workbook-paste-skip-blanks" label={t("pasteSpecial.skipBlanks")} checked={model.options.skipBlanks}
        disabled={busy || !model.skipBlanksEnabled} onChange={event => update({skipBlanks: event.target.checked})} />
      <Checkbox data-testid="workbook-paste-transpose" label={t("pasteSpecial.transpose")} checked={model.options.transpose}
        disabled={busy || !model.transposeEnabled} onChange={event => update({transpose: event.target.checked})} />
    </div>
    {error ? <InlineError className="mt-3">{error}</InlineError> : null}
  </ModalDialog>;
}
