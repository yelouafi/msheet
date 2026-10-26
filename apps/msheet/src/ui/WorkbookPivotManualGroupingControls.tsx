import {useRef} from "react";
import {getWorkbookPivotManualGroupingReadModel, type WorkbookPivotEditorCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {TextInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Model = NonNullable<ReturnType<typeof getWorkbookPivotManualGroupingReadModel>>;
/** Group names and a new group: one-shot drafts applied with their buttons (a group needs its members chosen first). */
function Settings({model, owner, onCommand, displayLanguage}: {model: Model; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [current, setDraft, reset, dirty] = useOwnedDraft(owner, {target: model.target, fieldName: model.fieldName,
    names: model.groups.map(group => group.name), name: "", selected: [] as number[]});
  const run = (command: WorkbookPivotEditorCommand | null) => void onCommand(command).then(committed => {if (committed && active.current === owner) reset();});
  return <>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) run({...current.target,
      edit: {kind: "rename", fieldName: current.fieldName, groups: model.groups.map((group, index) => ({id: group.id, name: current.names[index] ?? group.name}))}});}}>
      <Field label={t("pivotTable.manualGrouping.fieldName")}><TextInput maxLength={255} required
        value={current.fieldName} onChange={event => setDraft({...current, fieldName: event.target.value})} /></Field>
      {model.groups.map((group, index) => <div key={group.id} className="flex flex-col gap-1 rounded-control border border-border p-2">
        <Field label={t("pivotTable.manualGrouping.groupName", {index: index + 1})}><TextInput maxLength={255} required
          value={current.names[index] ?? group.name} onChange={event => setDraft({...current, names: current.names.map((name, i) => i === index ? event.target.value : name)})} /></Field>
        <span className="text-caption text-fg-muted">{group.itemLabels.map(label => label ?? t("pivotTable.baseItem.blank")).join(", ")}</span>
        <Button size="sm" className="self-start" disabled={!group.removeCommand} onClick={() => run(group.removeCommand)}>{t("contextMenu.ungroupPivotItems")}</Button>
      </div>)}
      {model.groups.length ? <Button type="submit" size="sm" className="self-start" disabled={!model.target}>{t("pivotTable.apply")}</Button> : null}
    </form>
    {model.canCreate ? <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) run({...current.target,
      edit: {kind: "create", fieldName: current.fieldName, name: current.name, memberIndices: current.selected}});}}>
      <Field label={t("pivotTable.manualGrouping.groupName", {index: model.groups.length + 1})}><TextInput maxLength={255} required
        value={current.name} onChange={event => setDraft({...current, name: event.target.value})} /></Field>
      <fieldset className="flex max-h-48 flex-col gap-1 overflow-y-auto rounded-control border border-border p-2"><legend className="text-control text-fg-secondary">{t("pivotTable.manualGrouping.members")}</legend>
        {model.members.filter(member => !member.assigned).map(member => <Checkbox key={member.key} checked={current.selected.includes(member.index)}
          label={member.label ?? t("pivotTable.baseItem.blank")}
          onChange={event => setDraft({...current, selected: event.target.checked ? [...current.selected, member.index] : current.selected.filter(index => index !== member.index)})} />)}
      </fieldset>
      <Button type="submit" size="sm" className="self-start" disabled={!model.target || current.selected.length < model.minimumMemberCount}>{t("contextMenu.groupPivotItems")}</Button>
    </form> : null}
    {dirty ? <Button size="sm" className="self-start" onClick={reset}>{t("pivotTable.cancel")}</Button> : null}
  </>;
}
export function WorkbookPivotManualGroupingControls({session, pivotId, fieldId, open, onOpenChange, owner, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; open?: boolean; onOpenChange?(open: boolean): void; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  return <PanelSection title={t("pivotTable.manualGroups")} collapsible open={open} onOpenChange={onOpenChange} className="w-full" testId={`workbook-pivot-manual-grouping-${fieldId}`}>
    <Content session={session} pivotId={pivotId} fieldId={fieldId} owner={owner} onCommand={onCommand} displayLanguage={displayLanguage} />
  </PanelSection>;
}
function Content({session, pivotId, fieldId, owner, onCommand, displayLanguage}: {
  session: WorkbookSession; pivotId: string; fieldId: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  let model: Model | null;
  try {model = getWorkbookPivotManualGroupingReadModel(session.snapshot(), pivotId, fieldId);} catch {return <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError>;}
  return model ? <Settings model={model} owner={owner} onCommand={onCommand} displayLanguage={displayLanguage} /> : null;
}
