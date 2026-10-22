import {useId, useRef} from "react";
import {formatCellRange, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField, type ReferencePicker} from "./controls/use-reference-pick-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Placement = WorkbookPivotEditorReadModel["placement"];
/** Move or duplicate the report: a one-shot draft with its button (not a panel draft); the location picks from any sheet. */
export function WorkbookPivotPlacementControls({placement, duplicate, owner, picker, onCommand, displayLanguage}: {
  placement: Placement; duplicate?: {target: WorkbookPivotEditorReadModel["duplicateTarget"]; name: string; anchor: string}; owner: object; picker: ReferencePicker;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [current, setDraft, reset, dirty] = useOwnedDraft<object, {target: Placement["target"] | WorkbookPivotEditorReadModel["duplicateTarget"]; sheetId: string; anchor: string; name: string}>(owner,
    {target: duplicate ? duplicate.target : placement.target, sheetId: placement.sheetId, anchor: duplicate ? duplicate.anchor : placement.anchor, name: duplicate?.name ?? ""});
  // A pick on another sheet moves the destination there: the worksheet select follows it. The location is one cell: a
  // dragged range gives its top-left cell (Excel).
  const pickId = useId();
  const pick = useReferencePickField({picker, targetId: `${pickId}:location`, mode: "range", allowMultiple: false, sheetPolicy: "any",
    ownerSheetId: current.sheetId, onCommit: result => setDraft({...current, sheetId: result.sheetId, anchor: formatCellRange({start: result.ranges[0].start, end: result.ranges[0].start})})});
  return <PanelSection title={t(duplicate ? "pivotTable.duplicateTitle" : "pivotTable.moveTitle")} collapsible testId={duplicate ? "workbook-pivot-duplicate" : "workbook-pivot-placement"}>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target && !pick.picking) {
      const command = current.target.kind === "session.duplicatePivotReport"
        ? {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor, name: current.name}
        : {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor};
      void onCommand(command).then(committed => {if (committed && active.current === owner) reset();});
    }}}>
      {duplicate ? <Field label={t("pivotTable.customName")}><TextInput required maxLength={255} value={current.name}
        onChange={event => setDraft({...current, name: event.target.value})} /></Field> : null}
      <Field label={t("pivotTable.worksheet")}><Select value={current.sheetId}
        onChange={event => setDraft({...current, sheetId: event.target.value})}>{placement.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}</Select></Field>
      <ReferenceField pick={pick} required label={t("pivotTable.location")} inputTestId={duplicate ? "workbook-pivot-duplicate-anchor" : "workbook-pivot-move-anchor"} size="sm"
        value={current.anchor} readOnly={pick.picking} pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")}
        onValueChange={value => setDraft({...current, anchor: value})} />
      <div className="flex gap-2"><Button type="submit" size="sm" variant="primary" disabled={!current.target}>{t(duplicate ? "pivotTable.duplicate" : "pivotTable.move")}</Button>
        {dirty ? <Button size="sm" onClick={reset}>{t("pivotTable.cancel")}</Button> : null}</div>
    </form>
  </PanelSection>;
}
