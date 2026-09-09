import {useRef, useState} from "react";
import {getWorkbookPivotAxisFilterReadModel, type WorkbookPivotAxisFilterEdit, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Model = NonNullable<ReturnType<typeof getWorkbookPivotAxisFilterReadModel>>;
type Props = {session: WorkbookSession; pivotId: string; fieldId: string; label: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting};
export function WorkbookPivotAxisFilterControls(props: Props) {
  const {t} = getUiStrings(props.displayLanguage), [expanded, setExpanded] = useState(false);
  return <details className="w-full text-xs" onToggle={event => setExpanded(event.currentTarget.open)} data-testid={`workbook-pivot-axis-filter-${props.fieldId}`}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.filterField", {label: props.label})}</summary>
    {expanded ? <Content {...props} /> : null}
  </details>;
}
function Content(props: Props) {
  const {t} = getUiStrings(props.displayLanguage), [search, setSearch] = useState("");
  let model: Model | null;
  try {model = getWorkbookPivotAxisFilterReadModel(props.session.snapshot(), props.pivotId, props.fieldId);} catch {return <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p>;}
  if (!model) return null;
  const all = model.allSelected, some = model.someSelected;
  return <div className="flex flex-col gap-2 py-1">
    <input className="rounded border border-gray-300 p-1" value={search} aria-label={t("pivotTable.filterSearch", {label: model.fieldName})}
      placeholder={t("pivotTable.filterSearchPlaceholder")} onChange={event => setSearch(event.target.value)} />
    <label className="flex items-center gap-2"><input type="checkbox" checked={all} ref={node => {if (node) node.indeterminate = some && !all;}}
      disabled={!model.allCommand} onChange={event => void props.onCommand(event.target.checked ? model!.allCommand : model!.noneCommand)} />{t("filterMenu.selectAllCheckbox")}</label>
    <div className="flex max-h-48 flex-col gap-1 overflow-y-auto">
      {model.members.filter(member => (member.label ?? t("pivotTable.filterBlank")).toLocaleLowerCase().includes(search.toLocaleLowerCase())).map(member => {
        const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
        return <label key={member.key} className="flex items-center gap-2"><input type="checkbox" aria-label={label} checked={member.selected} disabled={!member.command}
          onChange={() => void props.onCommand(member.command)} /><span className="min-w-0 flex-1 break-words">{label}</span><span className="text-gray-500">{member.count}</span></label>;
      })}
    </div>
    {(["label", "value", "rank"] as const).map(kind => <Condition key={kind} kind={kind} model={model!} owner={props.owner} onCommand={props.onCommand} displayLanguage={props.displayLanguage} />)}
    <button type="button" className="self-start rounded border border-gray-300 px-2 py-1" disabled={!model.target}
      onClick={() => void props.onCommand(model!.clearCommands.find(option => option.filterKind === "all")!.command)}>{t("pivotTable.filterClear")}</button>
  </div>;
}
function Condition({kind, model, owner, onCommand, displayLanguage}: {kind: "label" | "value" | "rank"; model: Model; owner: object;
  onCommand: Props["onCommand"]; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  type Edit = Extract<WorkbookPivotAxisFilterEdit, {kind: "label" | "value" | "rank"}>;
  const [draft, setDraft] = useState<{owner: object; target: Model["target"]; edit: Edit}>();
  const active = useRef(owner); active.current = owner;
  const current = draft?.owner === owner ? draft : {owner, target: model.target, edit: {kind, ...model[kind]} as Edit};
  const edit = current.edit;
  const update = (patch: Partial<Edit>) => setDraft({...current, edit: {...edit, ...patch} as Edit});
  const caption = kind === "label" ? "pivotTable.labelFilters" : kind === "value" ? "pivotTable.valueFilters" : "pivotTable.top10Filter";
  return <details className="rounded border border-gray-200 p-1" data-testid={`workbook-pivot-axis-${kind}-${model.id}`}>
    <summary className="cursor-pointer py-1 font-medium">{t(caption)}</summary>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) void onCommand({...current.target, edit})
      .then(committed => {if (committed && active.current === owner) setDraft(undefined);});}}>
      {edit.kind !== "label" ? <label className="flex flex-col gap-1">{t("pivotTable.valueFilterMeasure")}
        <select className="rounded border border-gray-300 p-1" value={edit.measureId} onChange={event => update({measureId: event.target.value})}>
          {model.measures.map(measure => <option key={measure.id} value={measure.id}>{measure.label}</option>)}
        </select>
      </label> : null}
      {edit.kind === "rank" ? <>
        <label className="flex flex-col gap-1">{t("pivotTable.rankFilterDirection")}<select className="rounded border border-gray-300 p-1" value={edit.direction}
          onChange={event => update({direction: event.target.value as "top" | "bottom"})}>
          {(["top", "bottom"] as const).map(direction => <option key={direction} value={direction}>{t(`pivotTable.rankFilter.${direction}`)}</option>)}
        </select></label>
        <label className="flex flex-col gap-1">{t("pivotTable.rankFilterCount")}<input className="rounded border border-gray-300 p-1" value={edit.count} onChange={event => update({count: event.target.value})} /></label>
      </> : <>
        <label className="flex flex-col gap-1">{t("pivotTable.labelFilterOperator")}<select className="rounded border border-gray-300 p-1" value={edit.operator}
          onChange={event => update({operator: event.target.value as typeof edit.operator})}>
          {(edit.kind === "label" ? model.labelOperators : model.valueOperators).map(operator => <option key={operator} value={operator}>
            {t(`pivotTable.${edit.kind === "label" ? "labelFilter" : "valueFilter"}.${operator}` as Parameters<typeof t>[0])}
          </option>)}
        </select></label>
        <label className="flex flex-col gap-1">{t("pivotTable.labelFilterValue")}<input className="rounded border border-gray-300 p-1" value={edit.value} onChange={event => update({value: event.target.value})} /></label>
        {edit.kind === "value" && (edit.operator === "between" || edit.operator === "notBetween") ? <label className="flex flex-col gap-1">{t("pivotTable.valueFilterMaximum")}
          <input className="rounded border border-gray-300 p-1" value={edit.secondValue ?? ""} onChange={event => update({secondValue: event.target.value})} /></label> : null}
      </>}
      <div className="flex flex-wrap gap-1">
        <button type="submit" className="rounded border border-gray-300 px-2 py-1" disabled={!model.target || kind !== "label" && !model.measures.length}>{t("pivotTable.filterApply")}</button>
        <button type="button" className="rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.filterCancel")}</button>
        <button type="button" className="rounded border border-gray-300 px-2 py-1" disabled={!model.target}
          onClick={() => void onCommand(model.clearCommands.find(option => option.filterKind === kind)!.command).then(committed => {if (committed && active.current === owner) setDraft(undefined);})}>{t("pivotTable.filterClear")}</button>
      </div>
    </form>
  </details>;
}
