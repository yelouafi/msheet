import {useWorkbookPivotFieldPointer} from "./use-workbook-pivot-field-pointer";
import {WorkbookInsertChartButton} from "./WorkbookInsertChartButton";
import {WorkbookInsertSlicerControls} from "./WorkbookInsertSlicerControls";
import {WorkbookPivotSourceControls} from "./WorkbookPivotSourceControls";
import {WorkbookPivotPlacementControls} from "./WorkbookPivotPlacementControls";
import {WorkbookPivotManualGroupingControls} from "./WorkbookPivotManualGroupingControls";
import {WorkbookPivotNumericGroupingControls} from "./WorkbookPivotNumericGroupingControls";
import {WorkbookPivotAxisPresentationControls} from "./WorkbookPivotAxisPresentationControls";
import {WorkbookPivotAxisFilterControls} from "./WorkbookPivotAxisFilterControls";
import {WorkbookPivotItemFilterControls} from "./WorkbookPivotItemFilterControls";
import {WorkbookPivotMeasureControls} from "./WorkbookPivotMeasureControls";
import {WorkbookPivotPresentationControls} from "./WorkbookPivotPresentationControls";
import {useEffect, useMemo, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand, type WorkbookSession} from "./spreadsheet-ui-session";
import {InspectorPanelHeaderView} from "./InspectorPrimitivesView";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
const labels = {filters: "pivotTable.area.filters", columns: "pivotTable.area.columns", rows: "pivotTable.area.rows", values: "pivotTable.area.values"} as const;
const buttonClass = "rounded border border-gray-300 px-2 py-1 text-xs hover:bg-gray-50 disabled:opacity-40";

/** Browser drafts and async settlement only; field meaning comes from session. */
export function WorkbookPivotTablePanel({session, pivotId, displayLanguage, onClose, onCollapse = onClose}: {
  session: WorkbookSession; pivotId: string; displayLanguage?: DisplayLanguageSetting; onClose: () => void; onCollapse?: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const owner = useMemo(() => ({session, pivotId}), [session, pivotId]);
  const active = useRef<typeof owner | null>(owner); active.current = owner;
  const busy = useRef<typeof owner | null>(null);
  const [pending, setPending] = useState<typeof owner | null>(null), [failure, setFailure] = useState<{owner: typeof owner; key: UiMessageKey}>();
  const [draft, setDraft] = useState<{owner: typeof owner; value: string}>(), [query, setQuery] = useState("");
  const close = useRef(onClose); close.current = onClose;
  useEffect(() => {active.current = owner; return () => {if (active.current === owner) active.current = null;};}, [owner]);
  let model: ReturnType<typeof getWorkbookPivotEditorReadModel> = null, readFailed = false;
  try {model = getWorkbookPivotEditorReadModel(snapshot, pivotId);} catch {readFailed = true;}
  const unavailable = !readFailed && (!model || !snapshot.workbook.sheets.some(sheet => sheet.id === model!.sheetId && sheet.visibility === "visible"));
  useEffect(() => {if (unavailable) close.current();}, [owner, unavailable]);
  const run = async (command: WorkbookPivotEditorCommand | null) => {
    if (!command || busy.current === owner || active.current !== owner) return false;
    busy.current = owner; setPending(owner); setFailure(undefined);
    const errorKey = (command.kind === "session.refreshPivot" || command.kind === "session.refreshAllPivots") ? "pivotTable.error.refreshFailed"
      : command.kind === "session.editPivotSource" ? "pivotTable.error.changeSourceFailed"
      : command.kind === "session.deletePivot" ? "pivotTable.error.deleteFailed" : "pivotTable.error.fieldUpdateFailed";
    try {
      const outcome = await session.execute(command);
      if (active.current !== owner) return false;
      if (outcome.status === "rejected" && outcome.code !== "canceled") setFailure({owner,
        key: outcome.code === "invalidPivotGrouping" && command.kind === "session.editPivotGrouping" && command.edit.kind === "numeric"
          ? "pivotTable.error.invalidNumericGrouping" : outcome.code === "invalidPivotMeasureCaption" ? "pivotTable.error.invalidCaption" : outcome.code === "invalidPivotMeasureFormat" ? "pivotTable.error.invalidNumberFormat" : outcome.code === "duplicatePivotMeasureCaption" ? "pivotTable.error.duplicateCaption" : errorKey});
      else if (command.kind === "session.renamePivot") setDraft(undefined);
      return outcome.status === "committed";
    } catch {if (active.current === owner) setFailure({owner, key: errorKey}); return false;}
    finally {if (active.current === owner) {busy.current = null; setPending(null);}}
  };
  const drag = useWorkbookPivotFieldPointer(session, pivotId, !!model?.enabled && pending !== owner && !readFailed, run);
  if (unavailable) return null;
  return <section ref={drag.panel} className="flex h-full min-h-0 flex-col bg-white" data-testid="workbook-pivot-panel">
    <InspectorPanelHeaderView title={t("pivotTable.fieldListTitle")} subtitle={model?.report.name}
      displayLanguage={displayLanguage} onClose={onClose} onCollapse={onCollapse} />
    {readFailed ? <p role="alert" className="p-3 text-sm text-red-700">{t("pivotTable.error.fieldUpdateFailed")}</p> : model ? <>
      {failure?.owner === owner ? <p role="alert" className="px-3 py-2 text-sm text-red-700">{t(failure.key)}</p> : null}
      <fieldset disabled={!model.enabled || pending === owner} className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto p-3 text-sm">
        <form className="flex gap-2" onSubmit={event => {event.preventDefault(); void run({kind: "session.renamePivot", pivotId,
          sheetId: model!.sheetId, expectedRevision: model!.expectedRevision, name: draft?.owner === owner ? draft.value : model!.report.name});}}>
          <input className="min-w-0 flex-1 rounded border border-gray-300 px-2 py-1" aria-label={t("workbook.rename", {name: model.report.name})}
            data-testid="workbook-pivot-name" value={draft?.owner === owner ? draft.value : model.report.name}
            onChange={event => setDraft({owner, value: event.target.value})} />
          <button className={buttonClass} type="submit">{t("pivotTable.apply")}</button>
        </form>
        <div className="flex gap-2">
          <button className={buttonClass} type="button" disabled={!model.refreshCommand} onClick={() => void run(model!.refreshCommand)}>{t("pivotTable.refresh")}</button>
          <button className={buttonClass} type="button" disabled={!model.refreshAllCommand} onClick={() => void run(model!.refreshAllCommand)}>{t("pivotTable.refreshAll")}</button>
          <button className={buttonClass} type="button" disabled={!model.deleteCommand} onClick={() => void run(model!.deleteCommand)}>{t("pivotTable.delete")}</button>
        </div>
        {model.retained?.sourceChanged ? <p role="status" className="text-xs text-amber-800">{t("pivotTable.sourceChanged")}</p> : null}
        <WorkbookPivotPlacementControls placement={model.placement} owner={owner} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPlacementControls placement={model.placement} duplicate={{target: model.duplicateTarget, name: model.duplicateName, anchor: model.duplicateAnchor}} owner={owner} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookInsertChartButton session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage}
          onOutcome={result => {if (result.status === "rejected") setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"});}}
          onError={() => setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"})} />
        <WorkbookInsertSlicerControls session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage} />
        <WorkbookPivotSourceControls settings={model.sourceSettings} pivotId={pivotId} owner={owner} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPresentationControls presentation={model.presentation} onCommand={command => void run(command)} displayLanguage={displayLanguage} />
        <label className="flex flex-col gap-1">{t("pivotTable.searchFields")}
          <input className="rounded border border-gray-300 px-2 py-1" value={query} onChange={event => setQuery(event.target.value)} />
        </label>
        <div className="flex flex-col gap-1">
          <h3 className="font-semibold">{t("pivotTable.availableFields")}</h3>
          {model.fields.filter(field => field.name.toLocaleLowerCase().includes(query.toLocaleLowerCase())).map(field => <div key={field.id} className="flex items-center gap-2" data-testid={`workbook-pivot-field-${field.id}`}>
            <button type="button" className="min-h-6 min-w-6 cursor-grab touch-none rounded px-1" aria-label={`${t("pivotTable.addTo")} ${field.name}`} data-testid={`pivot-drag-field-${field.id}`} onPointerDown={event => drag.begin(event, {kind: "field", fieldId: field.id})}>⠿</button>
            <span className="min-w-0 flex-1 truncate">{field.name}</span>
            <select className="max-w-36 rounded border border-gray-300 px-1 py-1 text-xs" value="" aria-label={`${t("pivotTable.addTo")} ${field.name}`}
              onChange={event => void run(field.addCommands.find(option => option.area === event.target.value)?.command ?? null)}>
              <option value="">{t("pivotTable.addTo")}</option>
              {field.addCommands.map(option => <option key={option.area} value={option.area} disabled={!option.command}>{t(option.addsAnotherMeasure ? "pivotTable.addAnotherValue" : labels[option.area])}</option>)}
            </select>
          </div>)}
        </div>
        {model.areas.map(area => <section key={area.area} className="flex flex-col gap-2 rounded border border-gray-200 p-2" data-testid={`workbook-pivot-area-${area.area}`} data-pivot-drop-area={area.area} data-pivot-drop-active={drag.dropTarget?.startsWith(`${area.area}:`) || undefined} style={drag.dropTarget?.startsWith(`${area.area}:`) ? {outline: "2px solid #16a34a"} : undefined}>
          <h3 className="font-semibold">{t(labels[area.area])}</h3>
          {area.items.length ? area.items.map(item => <div key={item.id} className="flex flex-wrap items-center gap-1 rounded bg-gray-50 p-1" data-testid={`workbook-pivot-item-${item.id}`} data-pivot-drop-item={item.id}>
            <div className="flex w-full items-center gap-1"><button type="button" className="min-h-6 min-w-6 cursor-grab touch-none rounded px-1" aria-label={`${t("pivotTable.moveTo")} ${item.name}`} data-testid={`pivot-drag-item-${item.id}`} onPointerDown={event => drag.begin(event, {kind: "item", area: area.area, itemId: item.id})}>⠿</button><span className="min-w-0 truncate">{item.name}</span></div>
            <select value="" className="min-w-0 flex-1 rounded border border-gray-300 px-1 py-1 text-xs" aria-label={`${t("pivotTable.moveTo")} ${item.name}`}
              onChange={event => void run(item.moveCommands.find(option => option.area === event.target.value)?.command ?? null)}>
              <option value="">{t("pivotTable.moveTo")}</option>
              {item.moveCommands.map(option => <option key={option.area} value={option.area} disabled={!option.command}>{t(labels[option.area])}</option>)}
            </select>
            <button className={buttonClass} type="button" aria-label={t("pivotTable.moveUp")} disabled={!item.moveEarlierCommand} onClick={() => void run(item.moveEarlierCommand)}>↑</button>
            <button className={buttonClass} type="button" aria-label={t("pivotTable.moveDown")} disabled={!item.moveLaterCommand} onClick={() => void run(item.moveLaterCommand)}>↓</button>
            <button className={buttonClass} type="button" aria-label={t("pivotTable.removeField", {label: item.name})} disabled={!item.removeCommand} onClick={() => void run(item.removeCommand)}>×</button>
            {item.manualGroupingAvailable ? <WorkbookPivotManualGroupingControls session={session} pivotId={pivotId} fieldId={item.fieldId} label={item.name} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
            {item.numericGrouping ? <WorkbookPivotNumericGroupingControls session={session} pivotId={model.report.id} grouping={item.numericGrouping} fieldId={item.fieldId} label={item.name} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
            {item.dateGrouping ? <label className="flex w-full flex-col gap-1 text-xs">{t("pivotTable.dateGroupingFor", {label: item.name})}
              <select className="rounded border border-gray-300 p-1" data-testid={`workbook-pivot-date-grouping-${item.fieldId}`} value={item.dateGrouping.selectedKey}
                onChange={event => void run(item.dateGrouping!.options.find(option => option.key === event.target.value)?.command ?? null)}>
                {item.dateGrouping.options.map(option => <option key={option.key} value={option.key} disabled={!option.command}>{t(`pivotTable.dateGrouping.${option.key}`)}</option>)}
              </select>
            </label> : null}
            {area.area === "rows" || area.area === "columns" ? model.axisFields.filter(field => field.sourceFieldId === item.fieldId).map(field => <WorkbookPivotAxisPresentationControls key={field.id} session={session} pivotId={pivotId} fieldId={field.id} label={field.label} onCommand={run} displayLanguage={displayLanguage} />) : null}
            {area.area === "rows" || area.area === "columns" ? model.axisFields.filter(field => field.sourceFieldId === item.fieldId).map(field => <WorkbookPivotAxisFilterControls key={field.id} session={session} pivotId={pivotId} fieldId={field.id} label={field.label} owner={owner} onCommand={run} displayLanguage={displayLanguage} />) : null}
            {area.area === "filters" ? <WorkbookPivotItemFilterControls session={session} pivotId={pivotId} filterId={item.id} onCommand={run} displayLanguage={displayLanguage} /> : null}
            {area.area === "values" ? <WorkbookPivotMeasureControls key={`${model.pivotId}:${item.id}`} measure={model.measures.find(measure => measure.id === item.id)!}
              numberFormatSettings={model.numberFormatSettings} session={session} pivotId={pivotId} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
          </div>) : <p className="text-xs text-gray-500">{t("pivotTable.noFields")}</p>}
        </section>)}
      </fieldset>
    </> : null}
  </section>;
}
