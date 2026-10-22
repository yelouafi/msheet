import {useRef} from "react";
import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Field} from "./kit/Field";
import {Select, TextInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Placement = WorkbookPivotEditorReadModel["placement"];
/** Move or duplicate the report: a one-shot draft with its button (the location stays a text input until slice 9c). */
export function WorkbookPivotPlacementControls({placement, duplicate, owner, onCommand, displayLanguage}: {
  placement: Placement; duplicate?: {target: WorkbookPivotEditorReadModel["duplicateTarget"]; name: string; anchor: string}; owner: object; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [current, setDraft, reset, dirty] = useOwnedDraft<object, {target: Placement["target"] | WorkbookPivotEditorReadModel["duplicateTarget"]; sheetId: string; anchor: string; name: string}>(owner,
    {target: duplicate ? duplicate.target : placement.target, sheetId: placement.sheetId, anchor: duplicate ? duplicate.anchor : placement.anchor, name: duplicate?.name ?? ""});
  return <PanelSection title={t(duplicate ? "pivotTable.duplicateTitle" : "pivotTable.moveTitle")} collapsible testId={duplicate ? "workbook-pivot-duplicate" : "workbook-pivot-placement"}>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) {
      const command = current.target.kind === "session.duplicatePivotReport"
        ? {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor, name: current.name}
        : {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor};
      void onCommand(command).then(committed => {if (committed && active.current === owner) reset();});
    }}}>
      {duplicate ? <Field label={t("pivotTable.customName")}><TextInput required maxLength={255} value={current.name}
        onChange={event => setDraft({...current, name: event.target.value})} /></Field> : null}
      <Field label={t("pivotTable.worksheet")}><Select value={current.sheetId}
        onChange={event => setDraft({...current, sheetId: event.target.value})}>{placement.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}</Select></Field>
      <Field label={t("pivotTable.location")}><TextInput required value={current.anchor}
        onChange={event => setDraft({...current, anchor: event.target.value})} /></Field>
      <div className="flex gap-2"><Button type="submit" size="sm" variant="primary" disabled={!current.target}>{t(duplicate ? "pivotTable.duplicate" : "pivotTable.move")}</Button>
        {dirty ? <Button size="sm" onClick={reset}>{t("pivotTable.cancel")}</Button> : null}</div>
    </form>
  </PanelSection>;
}
