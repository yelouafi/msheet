import {useRef} from "react";
import {formatCellRange, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {Select} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField, type ReferencePicker} from "./controls/use-reference-pick-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Settings = WorkbookPivotEditorReadModel["sourceSettings"];
/** Change the source range: a one-shot draft with Apply (not a panel draft); the range picks from any sheet. */
export function WorkbookPivotSourceControls({settings, pivotId, owner, picker, onCommand, displayLanguage}: {
  settings: Settings; pivotId: string; owner: object; picker: ReferencePicker; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [current, setDraft, reset, dirty] = useOwnedDraft(owner, {target: settings.target, sheetId: settings.sheetId, range: settings.range});
  // A pick on another sheet moves the source there: the sheet select follows it.
  const pick = useReferencePickField({picker, targetId: `pivotSource:${pivotId}`, mode: "range", allowMultiple: false, sheetPolicy: "any",
    ownerSheetId: current.sheetId, onCommit: result => setDraft({...current, sheetId: result.sheetId, range: formatCellRange(result.ranges[0])})});
  return <PanelSection title={t("pivotTable.changeSourceTitle")} collapsible testId="workbook-pivot-source">
    {settings.reports.length > 1 ? <p className="text-caption text-fg-muted">{t("pivotTable.sharedSourceReports", {reports: settings.reports.filter(report => report.id !== pivotId).map(report => report.label).join(", ")})}</p> : null}
    <Checkbox checked={settings.automatic} disabled={!settings.refreshCommand}
      onChange={() => void onCommand(settings.refreshCommand)} label={t("pivotTable.refreshAutomatically")} />
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target && !pick.picking) {
      void onCommand({...current.target, edit: {kind: "range", sheetId: current.sheetId, range: current.range}}).then(committed => {if (committed && active.current === owner) reset();});
    }}}>
      <Field label={t("pivotTable.sourceWorksheet")}><Select value={current.sheetId}
        onChange={event => setDraft({...current, sheetId: event.target.value})}>{settings.sheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}</Select></Field>
      <ReferenceField pick={pick} required label={t("pivotTable.sourceRange")} inputTestId="workbook-pivot-source-range" size="sm" value={current.range}
        readOnly={pick.picking} pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")}
        onValueChange={value => setDraft({...current, range: value})} />
      <div className="flex gap-2"><Button type="submit" size="sm" variant="primary" disabled={!settings.target}>{t("pivotTable.apply")}</Button>
        {dirty ? <Button size="sm" onClick={reset}>{t("pivotTable.cancel")}</Button> : null}</div>
    </form>
  </PanelSection>;
}
