import {useRef, useState} from "react";
import {getWorkbookPivotManualGroupingReadModel, type WorkbookPivotEditorCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Model = NonNullable<ReturnType<typeof getWorkbookPivotManualGroupingReadModel>>;
function Settings({model, owner, onCommand, displayLanguage}: {model: Model; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [draft, setDraft] = useState<{owner: object; target: Model["target"]; fieldName: string; names: string[]; name: string; selected: number[]}>();
  const current = draft?.owner === owner ? draft : {owner, target: model.target, fieldName: model.fieldName, names: model.groups.map(group => group.name), name: "", selected: []};
  const run = (command: WorkbookPivotEditorCommand | null) => void onCommand(command).then(committed => {if (committed && active.current === owner) setDraft(undefined);});
  return <div className="flex flex-col gap-2 py-1">
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) run({...current.target,
      edit: {kind: "rename", fieldName: current.fieldName, groups: model.groups.map((group, index) => ({id: group.id, name: current.names[index] ?? group.name}))}});}}>
      <label className="flex flex-col gap-1">{t("pivotTable.manualGrouping.fieldName")}<input className="min-w-0 rounded border border-gray-300 p-1" maxLength={255} required
        value={current.fieldName} onChange={event => setDraft({...current, fieldName: event.target.value})} /></label>
      {model.groups.map((group, index) => <div key={group.id} className="flex flex-col gap-1 rounded border border-gray-200 p-2">
        <label className="flex flex-col gap-1">{t("pivotTable.manualGrouping.groupName", {index: index + 1})}<input className="min-w-0 rounded border border-gray-300 p-1" maxLength={255} required
          value={current.names[index] ?? group.name} onChange={event => setDraft({...current, names: current.names.map((name, i) => i === index ? event.target.value : name)})} /></label>
        <span>{group.itemLabels.map(label => label ?? t("pivotTable.baseItem.blank")).join(", ")}</span>
        <button type="button" disabled={!group.removeCommand} className="self-start rounded border border-gray-300 px-2 py-1" onClick={() => run(group.removeCommand)}>{t("contextMenu.ungroupPivotItems")}</button>
      </div>)}
      {model.groups.length ? <button type="submit" disabled={!model.target} className="self-start rounded border border-gray-300 px-2 py-1">{t("pivotTable.apply")}</button> : null}
    </form>
    {model.canCreate ? <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) run({...current.target,
      edit: {kind: "create", fieldName: current.fieldName, name: current.name, memberIndices: current.selected}});}}>
      <label className="flex flex-col gap-1">{t("pivotTable.manualGrouping.groupName", {index: model.groups.length + 1})}<input className="min-w-0 rounded border border-gray-300 p-1" maxLength={255} required
        value={current.name} onChange={event => setDraft({...current, name: event.target.value})} /></label>
      <fieldset className="flex max-h-48 flex-col gap-1 overflow-y-auto rounded border border-gray-200 p-2"><legend>{t("pivotTable.manualGrouping.members")}</legend>
        {model.members.filter(member => !member.assigned).map(member => <label key={member.key} className="flex items-center gap-2"><input type="checkbox" checked={current.selected.includes(member.index)}
          onChange={event => setDraft({...current, selected: event.target.checked ? [...current.selected, member.index] : current.selected.filter(index => index !== member.index)})} />{member.label ?? t("pivotTable.baseItem.blank")}</label>)}
      </fieldset>
      <button type="submit" disabled={!model.target || current.selected.length < model.minimumMemberCount} className="self-start rounded border border-gray-300 px-2 py-1">{t("contextMenu.groupPivotItems")}</button>
    </form> : null}
    {draft?.owner === owner ? <button type="button" className="self-start rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.cancel")}</button> : null}
  </div>;
}
export function WorkbookPivotManualGroupingControls({session, pivotId, fieldId, label, owner, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; label: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), [expanded, setExpanded] = useState(false);
  let model: Model | null = null, failed = false;
  if (expanded) {try {model = getWorkbookPivotManualGroupingReadModel(session.snapshot(), pivotId, fieldId);} catch {failed = true;}}
  return <details className="w-full text-xs" data-testid={`workbook-pivot-manual-grouping-${fieldId}`} onToggle={event => setExpanded(event.currentTarget.open)}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.manualGroupingFor", {label})}</summary>
    {failed ? <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p> : model ? <Settings model={model} owner={owner} onCommand={onCommand} displayLanguage={displayLanguage} /> : null}
  </details>;
}
