import {useRef, useState} from "react";
import {getWorkbookPivotNumericGroupingReadModel, type WorkbookSession, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
type Grouping = NonNullable<WorkbookPivotEditorReadModel["areas"][number]["items"][number]["numericGrouping"]>;
export function WorkbookPivotNumericGroupingControls({grouping: eagerGrouping, session, pivotId, fieldId, label, owner, onCommand, displayLanguage}: {
  grouping: Grouping; session: WorkbookSession; pivotId: string; fieldId: string; label: string; owner: object;
  onCommand: (command: WorkbookPivotEditorCommand | null) => Promise<boolean>; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), active = useRef(owner); active.current = owner;
  const [expanded, setExpanded] = useState(false);
  let grouping = eagerGrouping, failed = false;
  if (expanded) {try {grouping = getWorkbookPivotNumericGroupingReadModel(session.snapshot(), pivotId, fieldId) ?? eagerGrouping;} catch {failed = true;}}
  const [draft, setDraft] = useState<{owner: object; target: Grouping["target"]; start: string; end: string; step: string}>();
  const current = draft?.owner === owner ? draft : {owner, target: grouping.target, start: grouping.start, end: grouping.end, step: grouping.step};
  return <details className="w-full text-xs" onToggle={event => {
    setExpanded(event.currentTarget.open);
    if (event.currentTarget.open) event.currentTarget.querySelector<HTMLInputElement>('input')?.focus();
  }} data-testid={`workbook-pivot-numeric-grouping-${fieldId}`}>
    <summary className="cursor-pointer py-1 font-medium">{t("pivotTable.numericGroupingFor", {label})}
      {grouping.active ? <span className="block font-normal">{t("pivotTable.numericGrouping.active", {start: grouping.start, end: grouping.end, step: grouping.step})}</span> : null}
    </summary>
    {failed ? <p role="alert">{t("pivotTable.error.fieldUpdateFailed")}</p> : <form className="flex flex-col gap-2 py-1" onSubmit={event => {event.preventDefault(); if (current.target) {
      void onCommand({...current.target, edit: {kind: "numeric", start: current.start, end: current.end, step: current.step}})
        .then(committed => {if (committed && active.current === owner) setDraft(undefined);});
    }}}>
      {(["start", "end", "step"] as const).map(key => <label key={key} className="flex flex-col gap-1">{t(`pivotTable.numericGrouping.${key}`)}
        <input className="min-w-0 rounded border border-gray-300 p-1" inputMode="decimal" required maxLength={256}
          value={current[key]} onChange={event => setDraft({...current, [key]: event.target.value})} />
      </label>)}
      <div className="flex gap-2">
        <button type="submit" disabled={!grouping.target} className="rounded border border-gray-300 px-2 py-1">{t("pivotTable.apply")}</button>
        {draft?.owner === owner ? <button type="button" className="rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.cancel")}</button> : null}
        {grouping.clearCommand ? <button type="button" className="rounded border border-gray-300 px-2 py-1" onClick={() => void onCommand(grouping.clearCommand)
          .then(committed => {if (committed && active.current === owner) setDraft(undefined);})}>{t("pivotTable.numericGrouping.clear")}</button> : null}
      </div>
    </form>}
  </details>;
}
