import {useEffect, useRef, useState} from "react";
import {createWorkbookPivotInsertion, formatCellRange, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {RadioGroup} from "./kit/RadioGroup";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField} from "./controls/use-reference-pick-field";
import {useModalPickCollapse} from "./surface-modal-host";
export function WorkbookCreatePivotDialog({session, ...props}: {session: WorkbookSession; onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const [binding, setBinding] = useState<{session: WorkbookSession; insertion: ReturnType<typeof createWorkbookPivotInsertion>}>();
  useEffect(() => {const insertion = createWorkbookPivotInsertion(session); setBinding({session, insertion}); return () => insertion.dispose();}, [session]);
  return binding?.session === session ? <Content session={session} insertion={binding.insertion} {...props} /> : null;
}
function Content({session, insertion, onClose, returnFocusToGrid, displayLanguage}: {session: WorkbookSession; insertion: ReturnType<typeof createWorkbookPivotInsertion>;
  onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), model = insertion.read();
  const [mode, setMode] = useState<"newSheet" | "existingSheet">("newSheet"), [anchor, setAnchor] = useState("A1");
  // Without a captured source (a blank cell) the dialog still drafts: the source field starts empty and picks one.
  const draft = model.enabled ? model : model.draft;
  const [sheetId, setSheetId] = useState(draft ? draft.sourceSheetId : "");
  const [source, setSource] = useState(model.enabled ? model.sourceLabel : "");
  const [layout, setLayout] = useState<"recommended" | "empty">("recommended");
  const submission = useSessionSubmit({toError: () => t("pivotTable.error.creationFailed")}), {busy: pending, error} = submission;
  const dialog = useRef<ModalDialogHandle>(null), create = useRef<HTMLButtonElement>(null);
  // Both fields pick on any sheet: the source relative to its own sheet, the anchor to the destination sheet. The anchor
  // is one cell: a dragged range gives its top-left cell (Excel).
  const isTopmost = () => dialog.current?.isTopmost() ?? true;
  const sourcePick = useReferencePickField({picker: session, targetId: "pivotCreation:source", mode: "range", allowMultiple: false, sheetPolicy: "any",
    ownerSheetId: draft ? draft.sourceSheetId : session.snapshot().activeSheetId, isTopmost,
    onCommit: result => {setSource(result.value); submission.setError(undefined);}});
  const anchorPick = useReferencePickField({picker: session, targetId: "pivotCreation:anchor", mode: "range", allowMultiple: false, sheetPolicy: "any",
    ownerSheetId: sheetId || session.snapshot().activeSheetId, isTopmost,
    onCommit: result => {setSheetId(result.sheetId); setAnchor(formatCellRange({start: result.ranges[0].start, end: result.ranges[0].start})); submission.setError(undefined);}});
  const collapsed = useModalPickCollapse("pivotCreation", sourcePick.picking || anchorPick.picking);
  const submit = async () => {
    if (!draft) return;
    const result = await submission.run(() => insertion.submit({name: draft.name, initialFieldPlacement: layout, source,
      destination: mode === "newSheet" ? {kind: "newSheet", name: draft.newSheetName} : {kind: "existingSheet", sheetId, anchor}}));
    if (!result) return;
    if (result.status === "committed") dialog.current?.close();
    else if (result.status !== "rejected" || result.code !== "canceled") submission.setError(t(result.status === "rejected" && result.code === "wholeAxisUnsupported" ? "referenceField.wholeAxisUnsupported" : result.status === "rejected" && result.code === "staleRevision" ? "pivotTable.error.staleSource"
      : result.status === "rejected" && result.code === "invalidPivotDestination" ? "pivotTable.error.invalidDestination"
        : result.status === "rejected" && result.code === "invalidPivotSource" ? "pivotTable.error.invalidChangeSource" : "pivotTable.error.creationFailed"));
  };
  const sourceField = <ReferenceField pick={sourcePick} value={source} label={t("pivotTable.sourceRange")} inputTestId="workbook-pivot-insert-source"
    pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")} readOnly={sourcePick.picking} disabled={pending}
    hint={model.enabled && source.trim() === model.sourceLabel ? t("pivotTable.sourceCounts", {fields: model.fields.length, rows: model.rowCount}) : undefined}
    onValueChange={value => {setSource(value); submission.setError(undefined);}} />;
  const anchorField = <ReferenceField pick={anchorPick} value={anchor} label={t("pivotTable.location")} inputTestId="workbook-pivot-insert-anchor"
    pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")} readOnly={anchorPick.picking}
    onValueChange={value => {setAnchor(value); submission.setError(undefined);}} />;
  return <ModalDialog ref={dialog} title={t("pivotTable.title")} description={collapsed ? undefined : t("pivotTable.description")} size="lg" busy={pending}
    collapsed={collapsed} initialFocusRef={create} canClose={() => !submission.isBusy()} onClose={onClose} onReturnFocus={returnFocusToGrid}
    onSubmit={() => {if (!sourcePick.picking && !anchorPick.picking) void submit();}}
    footer={<>
      <Button disabled={pending} onClick={() => dialog.current?.close()}>{t("pivotTable.cancel")}</Button>
      <Button ref={create} type="submit" variant="primary" disabled={pending || !draft}>{t("pivotTable.create")}</Button>
    </>}>
    {collapsed ? <div className="mt-3">{sourcePick.picking ? sourceField : anchorField}</div> : <>
      {draft ? <div className="my-3">{sourceField}</div>
        : <p className="my-3 rounded-control border border-border bg-surface-muted p-2 text-control" data-testid="workbook-pivot-insert-source">{t("pivotTable.sourceUnavailable")}</p>}
      <fieldset disabled={pending || !draft} className="flex flex-col gap-3">
        <Field label={t("pivotTable.destination")}>
          <Select value={mode} onChange={event => setMode(event.target.value as typeof mode)}>
            <option value="newSheet">{t("pivotTable.newWorksheet")}</option><option value="existingSheet">{t("pivotTable.existingWorksheet")}</option>
          </Select>
        </Field>
        {mode === "existingSheet" && draft ? <>
          <Field label={t("pivotTable.worksheet")}>
            <Select value={sheetId} onChange={event => setSheetId(event.target.value)}>
              {draft.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}
            </Select>
          </Field>
          {anchorField}
        </> : null}
        <RadioGroup legend={t("pivotTable.layout")} orientation="horizontal" value={layout} onChange={setLayout} hint={t("pivotTable.layoutRecommendedHint")}
          options={[{value: "recommended", label: t("pivotTable.layoutRecommended")}, {value: "empty", label: t("pivotTable.layoutEmpty")}]} />
      </fieldset>
      {error || !draft ? <InlineError className="mt-3">{error ?? t("pivotTable.error.invalidSource")}</InlineError> : null}
    </>}
  </ModalDialog>;
}
