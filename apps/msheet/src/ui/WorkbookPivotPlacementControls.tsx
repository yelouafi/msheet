import {useRef, useState} from "react";
import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Placement = WorkbookPivotEditorReadModel["placement"];
export function WorkbookPivotPlacementControls({placement, duplicate, owner, onCommand, displayLanguage}: {
  placement: Placement; duplicate?: {target: WorkbookPivotEditorReadModel["duplicateTarget"]; name: string; anchor: string}; owner: object; onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [draft, setDraft] = useState<{owner: object; target: Placement["target"] | WorkbookPivotEditorReadModel["duplicateTarget"]; sheetId: string; anchor: string; name: string}>();
  const current = draft?.owner === owner ? draft : {owner, target: duplicate ? duplicate.target : placement.target, sheetId: placement.sheetId, anchor: duplicate ? duplicate.anchor : placement.anchor, name: duplicate?.name ?? ""};
  return <details className="text-xs" data-testid={duplicate ? "workbook-pivot-duplicate" : "workbook-pivot-placement"}>
    <summary className="cursor-pointer py-1 font-medium">{t(duplicate ? "pivotTable.duplicateTitle" : "pivotTable.moveTitle")}</summary>
    <form className="flex flex-col gap-2 py-1" onSubmit={event => {event.preventDefault(); if (current.target) {
      const command = current.target.kind === "session.duplicatePivotReport"
        ? {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor, name: current.name}
        : {...current.target, destinationSheetId: current.sheetId, anchor: current.anchor};
      void onCommand(command).then(committed => {if (committed && active.current === owner) setDraft(undefined);});
    }}}>
      {duplicate ? <label className="flex flex-col gap-1">{t("pivotTable.customName")}<input className="rounded border border-gray-300 p-1" required maxLength={255} value={current.name}
        onChange={event => setDraft({...current, name: event.target.value})} /></label> : null}
      <label className="flex flex-col gap-1">{t("pivotTable.worksheet")}<select className="rounded border border-gray-300 p-1" value={current.sheetId}
        onChange={event => setDraft({...current, sheetId: event.target.value})}>{placement.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}</select></label>
      <label className="flex flex-col gap-1">{t("pivotTable.location")}<input className="rounded border border-gray-300 p-1" required value={current.anchor}
        onChange={event => setDraft({...current, anchor: event.target.value})} /></label>
      <div className="flex gap-2"><button type="submit" disabled={!current.target} className="rounded border border-gray-300 px-2 py-1">{t(duplicate ? "pivotTable.duplicate" : "pivotTable.move")}</button>
        {draft?.owner === owner ? <button type="button" className="rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.cancel")}</button> : null}</div>
    </form>
  </details>;
}
