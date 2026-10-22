import {useRef, useState} from "react";
import {getWorkbookPivotAxisFilterReadModel, type WorkbookPivotAxisFilterEdit, type WorkbookSession, type WorkbookPivotEditorCommand} from "./spreadsheet-ui-session";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {PanelSection} from "./kit/PanelShell";
import {useOwnedDraft} from "./kit/use-commit-field";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Model = NonNullable<ReturnType<typeof getWorkbookPivotAxisFilterReadModel>>;
type Props = {session: WorkbookSession; pivotId: string; fieldId: string; label: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting};
export function WorkbookPivotAxisFilterControls(props: Props) {
  const {t} = getUiStrings(props.displayLanguage);
  return <PanelSection title={t("pivotTable.filterField", {label: props.label})} collapsible className="w-full" testId={`workbook-pivot-axis-filter-${props.fieldId}`}>
    <Content {...props} />
  </PanelSection>;
}
function Content(props: Props) {
  const {t} = getUiStrings(props.displayLanguage), [search, setSearch] = useState("");
  let model: Model | null;
  try {model = getWorkbookPivotAxisFilterReadModel(props.session.snapshot(), props.pivotId, props.fieldId);} catch {return <InlineError>{t("pivotTable.error.fieldUpdateFailed")}</InlineError>;}
  if (!model) return null;
  const all = model.allSelected, some = model.someSelected;
  return <>
    <TextInput value={search} aria-label={t("pivotTable.filterSearch", {label: model.fieldName})}
      placeholder={t("pivotTable.filterSearchPlaceholder")} onChange={event => setSearch(event.target.value)} />
    <Checkbox checked={all} ref={node => {if (node) node.indeterminate = some && !all;}} label={t("filterMenu.selectAllCheckbox")}
      disabled={!model.allCommand} onChange={event => void props.onCommand(event.target.checked ? model!.allCommand : model!.noneCommand)} />
    <div className="flex max-h-48 flex-col gap-1 overflow-y-auto">
      {model.members.filter(member => (member.label ?? t("pivotTable.filterBlank")).toLocaleLowerCase().includes(search.toLocaleLowerCase())).map(member => {
        const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
        return <Checkbox key={member.key} aria-label={label} checked={member.selected} disabled={!member.command} className="w-full"
          onChange={() => void props.onCommand(member.command)}
          label={<span className="flex min-w-0 flex-1 gap-2"><span className="min-w-0 flex-1 break-words">{label}</span><span className="text-fg-muted">{member.count}</span></span>} />;
      })}
    </div>
    {(["label", "value", "rank"] as const).map(kind => <Condition key={kind} kind={kind} model={model!} owner={props.owner} onCommand={props.onCommand} displayLanguage={props.displayLanguage} />)}
    <Button size="sm" className="self-start" disabled={!model.target}
      onClick={() => void props.onCommand(model!.clearCommands.find(option => option.filterKind === "all")!.command)}>{t("pivotTable.filterClear")}</Button>
  </>;
}
/** A label, value or top-10 condition: a one-shot draft applied with its Apply button (intermediate states are invalid). */
function Condition({kind, model, owner, onCommand, displayLanguage}: {kind: "label" | "value" | "rank"; model: Model; owner: object;
  onCommand: Props["onCommand"]; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  type Edit = Extract<WorkbookPivotAxisFilterEdit, {kind: "label" | "value" | "rank"}>;
  const [current, setDraft, reset] = useOwnedDraft(owner, {target: model.target, edit: {kind, ...model[kind]} as Edit});
  const active = useRef(owner); active.current = owner;
  const edit = current.edit;
  const update = (patch: Partial<Edit>) => setDraft({...current, edit: {...edit, ...patch} as Edit});
  const settle = (committed: boolean) => {if (committed && active.current === owner) reset();};
  const caption = kind === "label" ? "pivotTable.labelFilters" : kind === "value" ? "pivotTable.valueFilters" : "pivotTable.top10Filter";
  return <PanelSection title={t(caption)} collapsible className="rounded-control border border-border p-2" testId={`workbook-pivot-axis-${kind}-${model.id}`}>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); if (current.target) void onCommand({...current.target, edit}).then(settle);}}>
      {edit.kind !== "label" ? <Field label={t("pivotTable.valueFilterMeasure")}>
        <Select value={edit.measureId} onChange={event => update({measureId: event.target.value})}>
          {model.measures.map(measure => <option key={measure.id} value={measure.id}>{measure.label}</option>)}
        </Select>
      </Field> : null}
      {edit.kind === "rank" ? <>
        <Field label={t("pivotTable.rankFilterDirection")}><Select value={edit.direction}
          onChange={event => update({direction: event.target.value as "top" | "bottom"})}>
          {(["top", "bottom"] as const).map(direction => <option key={direction} value={direction}>{t(`pivotTable.rankFilter.${direction}`)}</option>)}
        </Select></Field>
        <Field label={t("pivotTable.rankFilterCount")}><TextInput value={edit.count} onChange={event => update({count: event.target.value})} /></Field>
      </> : <>
        <Field label={t("pivotTable.labelFilterOperator")}><Select value={edit.operator}
          onChange={event => update({operator: event.target.value as typeof edit.operator})}>
          {(edit.kind === "label" ? model.labelOperators : model.valueOperators).map(operator => <option key={operator} value={operator}>
            {t(`pivotTable.${edit.kind === "label" ? "labelFilter" : "valueFilter"}.${operator}` as Parameters<typeof t>[0])}
          </option>)}
        </Select></Field>
        <Field label={t("pivotTable.labelFilterValue")}><TextInput value={edit.value} onChange={event => update({value: event.target.value})} /></Field>
        {edit.kind === "value" && (edit.operator === "between" || edit.operator === "notBetween") ? <Field label={t("pivotTable.valueFilterMaximum")}>
          <TextInput value={edit.secondValue ?? ""} onChange={event => update({secondValue: event.target.value})} /></Field> : null}
      </>}
      <div className="flex flex-wrap gap-1">
        <Button type="submit" size="sm" variant="primary" disabled={!model.target || kind !== "label" && !model.measures.length}>{t("pivotTable.filterApply")}</Button>
        <Button size="sm" onClick={reset}>{t("pivotTable.filterCancel")}</Button>
        <Button size="sm" disabled={!model.target}
          onClick={() => void onCommand(model.clearCommands.find(option => option.filterKind === kind)!.command).then(settle)}>{t("pivotTable.filterClear")}</Button>
      </div>
    </form>
  </PanelSection>;
}
