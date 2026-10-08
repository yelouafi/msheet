import {WorkbookPivotValueCalculationControls} from "./WorkbookPivotValueCalculationControls";
import {DisplayFormatPickerView} from "./DisplayFormatPickerView";
import {useRef, useState} from "react";
import type {WorkbookPivotEditorCommand, WorkbookPivotEditorReadModel, WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Measure = WorkbookPivotEditorReadModel["measures"][number];
export function WorkbookPivotMeasureControls({measure, numberFormatSettings, session, pivotId, owner, onCommand, displayLanguage}: {measure: Measure; numberFormatSettings: WorkbookPivotEditorReadModel["numberFormatSettings"]; session: WorkbookSession; pivotId: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  const [expanded, setExpanded] = useState(false);
  const [draft, setDraft] = useState<{owner: object; target: Measure["target"]; caption: string; displayFormat: string}>();
  const active = useRef(owner); active.current = owner;
  const current = draft?.owner === owner ? draft : {owner, target: measure.target, caption: measure.caption, displayFormat: measure.displayFormat ?? ""};
  return <details onToggle={event => setExpanded(event.currentTarget.open)} className="w-full text-xs" data-testid={`workbook-pivot-measure-${measure.id}`}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.valueFieldSettings")}</summary>
    <label className="flex flex-col gap-1 py-1">{t("pivotTable.summarizeField", {label: measure.caption})}
      <select className="rounded border border-gray-300 p-1" value={measure.summarizeBy}
        onChange={event => void onCommand(measure.aggregations.find(option => option.summarizeBy === event.target.value)?.command ?? null)}>
        {measure.aggregations.map(option => <option key={option.summarizeBy} value={option.summarizeBy} disabled={!option.command}>{t(`pivotTable.aggregation.${option.summarizeBy}`)}</option>)}
      </select>
    </label>
    {expanded ? <WorkbookPivotValueCalculationControls session={session} pivotId={pivotId} measureId={measure.id} onCommand={onCommand} displayLanguage={displayLanguage} /> : null}
    <form className="flex flex-col gap-2 py-1" onSubmit={event => {event.preventDefault(); if (current.target) {
      void onCommand({...current.target, patch: {caption: current.caption, displayFormat: current.displayFormat || null}})
        .then(committed => {if (committed && active.current === owner) setDraft(undefined);});
    }}}>
      <label className="flex flex-col gap-1">{t("pivotTable.customName")}<input className="min-w-0 rounded border border-gray-300 p-1" maxLength={255}
        value={current.caption} onChange={event => setDraft({...current, caption: event.target.value})} /></label>
      <DisplayFormatPickerView {...numberFormatSettings} displayLanguage={displayLanguage} value={current.displayFormat || undefined}
        allowedOptionIds={["automatic", "number", "percent", "scientific", "currency", "currency-rounded"]}
        testId={`workbook-pivot-measure-format-${measure.id}`} rootClassName="w-full" buttonClassName="w-full justify-between px-2"
        onChange={displayFormat => setDraft({...current, displayFormat: displayFormat ?? ""})} />
      <label className="flex flex-col gap-1">{t("toolbar.numberFormat")}<input className="min-w-0 rounded border border-gray-300 p-1"
        value={current.displayFormat} onChange={event => setDraft({...current, displayFormat: event.target.value})} /></label>
      {draft?.owner === owner ? <button type="button" onClick={() => setDraft(undefined)} className="self-start rounded border border-gray-300 px-2 py-1">{t("pivotTable.cancel")}</button> : null}
      <button type="submit" disabled={!measure.target} className="self-start rounded border border-gray-300 px-2 py-1">{t("pivotTable.apply")}</button>
    </form>
  </details>;
}
