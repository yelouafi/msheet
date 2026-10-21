import {useEffect, useRef, useState} from "react";
import {createWorkbookPivotInsertion, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
export function WorkbookCreatePivotDialog({session, ...props}: {session: WorkbookSession; onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const [binding, setBinding] = useState<{session: WorkbookSession; insertion: ReturnType<typeof createWorkbookPivotInsertion>}>();
  useEffect(() => {const insertion = createWorkbookPivotInsertion(session); setBinding({session, insertion}); return () => insertion.dispose();}, [session]);
  return binding?.session === session ? <Content insertion={binding.insertion} {...props} /> : null;
}
function Content({insertion, onClose, returnFocusToGrid, displayLanguage}: {insertion: ReturnType<typeof createWorkbookPivotInsertion>;
  onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), model = insertion.read();
  const [mode, setMode] = useState<"newSheet" | "existingSheet">("newSheet"), [anchor, setAnchor] = useState("A1");
  const [sheetId, setSheetId] = useState(model.enabled ? model.sourceSheetId : "");
  const [automatic, setAutomatic] = useState(false);
  const submission = useSessionSubmit({toError: () => t("pivotTable.error.creationFailed")}), {busy: pending, error} = submission;
  const dialog = useRef<ModalDialogHandle>(null), create = useRef<HTMLButtonElement>(null);
  const submit = async () => {
    if (!model.enabled) return;
    const result = await submission.run(() => insertion.submit({name: model.name, initialFieldPlacement: automatic ? "automatic" : "empty",
      destination: mode === "newSheet" ? {kind: "newSheet", name: model.newSheetName} : {kind: "existingSheet", sheetId, anchor}}));
    if (!result) return;
    if (result.status === "committed") dialog.current?.close();
    else if (result.status !== "rejected" || result.code !== "canceled") submission.setError(t(result.status === "rejected" && result.code === "staleRevision" ? "pivotTable.error.staleSource" : result.status === "rejected" && result.code === "invalidPivotDestination" ? "pivotTable.error.invalidDestination" : "pivotTable.error.creationFailed"));
  };
  return <ModalDialog ref={dialog} title={t("pivotTable.title")} description={t("pivotTable.description")} size="lg" busy={pending}
    initialFocusRef={create} canClose={() => !submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid} onSubmit={() => {void submit();}}
    footer={<>
      <Button disabled={pending} onClick={() => dialog.current?.close()}>{t("pivotTable.cancel")}</Button>
      <Button ref={create} type="submit" variant="primary" disabled={pending || !model.enabled}>{t("pivotTable.create")}</Button>
    </>}>
    <p className="my-3 rounded-control border border-border bg-surface-muted p-2 text-control" data-testid="workbook-pivot-insert-source">{model.enabled ? model.sourceLabel : t("pivotTable.sourceUnavailable")}</p>
    <fieldset disabled={pending || !model.enabled} className="flex flex-col gap-3">
      <Field label={t("pivotTable.destination")}>
        <Select value={mode} onChange={event => setMode(event.target.value as typeof mode)}>
          <option value="newSheet">{t("pivotTable.newWorksheet")}</option><option value="existingSheet">{t("pivotTable.existingWorksheet")}</option>
        </Select>
      </Field>
      {mode === "existingSheet" && model.enabled ? <>
        <Field label={t("pivotTable.worksheet")}>
          <Select value={sheetId} onChange={event => setSheetId(event.target.value)}>
            {model.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}
          </Select>
        </Field>
        <Field label={t("pivotTable.location")}><TextInput value={anchor} onChange={event => setAnchor(event.target.value)} /></Field>
      </> : null}
      <Checkbox label={t("pivotTable.automaticFields")} checked={automatic} onChange={event => setAutomatic(event.target.checked)} />
    </fieldset>
    {error || !model.enabled ? <InlineError className="mt-3">{error ?? t("pivotTable.error.invalidSource")}</InlineError> : null}
  </ModalDialog>;
}
