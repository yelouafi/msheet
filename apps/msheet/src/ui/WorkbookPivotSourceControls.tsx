import {useRef, useState} from "react";
import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Settings = WorkbookPivotEditorReadModel["sourceSettings"];
export function WorkbookPivotSourceControls({settings, pivotId, owner, onCommand, displayLanguage}: {
  settings: Settings; pivotId: string; owner: object; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [draft, setDraft] = useState<{owner: object; target: Settings["target"]; sheetId: string; range: string}>();
  const current = draft?.owner === owner ? draft : {owner, target: settings.target, sheetId: settings.sheetId, range: settings.range};
  return <details className="text-xs" data-testid="workbook-pivot-source">
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.changeSourceTitle")}</summary>
    {settings.reports.length > 1 ? <p className="py-1 text-gray-600">{t("pivotTable.sharedSourceReports", {reports: settings.reports.filter(report => report.id !== pivotId).map(report => report.name).join(", ")})}</p> : null}
    <label className="flex items-center gap-2 py-1"><input type="checkbox" checked={settings.automatic} disabled={!settings.refreshCommand}
      onChange={() => void onCommand(settings.refreshCommand)} />{t("pivotTable.refreshAutomatically")}</label>
    <form className="flex flex-col gap-2 py-1" onSubmit={event => {event.preventDefault(); if (current.target) {
      void onCommand({...current.target, edit: {kind: "range", sheetId: current.sheetId, range: current.range}}).then(committed => {if (committed && active.current === owner) setDraft(undefined);});
    }}}>
      <label className="flex flex-col gap-1">{t("pivotTable.sourceWorksheet")}<select className="rounded border border-gray-300 p-1" value={current.sheetId}
        onChange={event => setDraft({...current, sheetId: event.target.value})}>{settings.sheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}</select></label>
      <label className="flex flex-col gap-1">{t("pivotTable.sourceRange")}<input className="rounded border border-gray-300 p-1" required value={current.range}
        onChange={event => setDraft({...current, range: event.target.value})} /></label>
      <div className="flex gap-2"><button type="submit" disabled={!settings.target} className="rounded border border-gray-300 px-2 py-1">{t("pivotTable.apply")}</button>
        {draft?.owner === owner ? <button type="button" className="rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.cancel")}</button> : null}</div>
    </form>
  </details>;
}
