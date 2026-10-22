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
import {useEffect, useMemo, useRef, useState, useSyncExternalStore, type RefObject} from "react";
import {getWorkbookPivotEditorReadModel, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {CloseIcon, DragHandleIcon, MoveDownIcon, MoveUpIcon} from "./icons";
import {Button, IconButton} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {PanelSection, PanelShell} from "./kit/PanelShell";
import {cx} from "./kit/class-names";
import {UiLanguageProvider} from "./kit/ui-language";
import {useCommitField, useDraftBase} from "./kit/use-commit-field";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {createPanelCommandQueue} from "./panel-command-queue";
import type {DisplayLanguageSetting} from "./display-language";
const labels = {filters: "pivotTable.area.filters", columns: "pivotTable.area.columns", rows: "pivotTable.area.rows", values: "pivotTable.area.values"} as const;
type Run = (command: WorkbookPivotEditorCommand | null, strict?: boolean) => Promise<boolean>;

/** The report name: a live commit field (Enter or blur renames, Escape reverts) against the revision it was edited on. */
function PivotNameField({model, run, displayLanguage}: {model: WorkbookPivotEditorReadModel; run: Run; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage);
  const target = model.enabled ? {pivotId: model.pivotId, sheetId: model.sheetId, expectedRevision: model.expectedRevision} : null;
  const field = useCommitField({value: model.report.name, format: name => name, parse: name => ({ok: true, value: name}),
    commit: (name: string): unknown => {const captured = base ?? target; return captured ? run({...captured, kind: "session.renamePivot", name}, true) : false;},
    failureMessage: t("pivotTable.error.fieldUpdateFailed")});
  const base: typeof target = useDraftBase(field.dirty, target);
  return <Field label={t("inspector.name")} error={field.error}><TextInput {...field.inputProps} data-testid="workbook-pivot-name" /></Field>;
}

/** Live PivotTable panel (docs/ui-shell.md, "Apply semantics"): browser drafts and async settlement only; field meaning comes from session. */
export function WorkbookPivotTablePanel({session, pivotId, displayLanguage, onClose, onTargetLost = onClose, onCollapse = onClose}: {
  session: WorkbookSession; pivotId: string; displayLanguage?: DisplayLanguageSetting; onClose: () => void;
  /** The report is gone (deleted, removed by undo, or its sheet hidden). Defaults to `onClose`. */
  onTargetLost?: () => void;
  onCollapse?: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const owner = useMemo(() => ({session, pivotId}), [session, pivotId]);
  const active = useRef<typeof owner | null>(owner); active.current = owner;
  const busy = useRef<typeof owner | null>(null);
  const queue = useMemo(() => createPanelCommandQueue(() => session.snapshot().workbook.revision), [owner]);
  const [pending, setPending] = useState<typeof owner | null>(null), [failure, setFailure] = useState<{owner: typeof owner; key: UiMessageKey}>();
  const [query, setQuery] = useState("");
  const lost = useRef(onTargetLost); lost.current = onTargetLost;
  useEffect(() => {active.current = owner; return () => {if (active.current === owner) active.current = null;};}, [owner]);
  let model: ReturnType<typeof getWorkbookPivotEditorReadModel> = null, readFailed = false;
  try {model = getWorkbookPivotEditorReadModel(snapshot, pivotId);} catch {readFailed = true;}
  const unavailable = !readFailed && (!model || !snapshot.workbook.sheets.some(sheet => sheet.id === model!.sheetId && sheet.visibility === "visible"));
  useEffect(() => {if (unavailable) lost.current();}, [owner, unavailable]);
  /**
   * `strict` (commit fields): a rejection throws its message, so the field keeps its draft and shows it inline. A field
   * commit (on blur) does not take the busy lock, so the click that blurred the field is not dropped.
   */
  const run: Run = async (command, strict = false) => {
    if (!command || active.current !== owner) return false;
    if (!strict && busy.current === owner) return false;
    if (!strict) {busy.current = owner; setPending(owner);}
    setFailure(undefined);
    const errorKey = (command.kind === "session.refreshPivot" || command.kind === "session.refreshAllPivots") ? "pivotTable.error.refreshFailed"
      : command.kind === "session.editPivotSource" ? "pivotTable.error.changeSourceFailed"
      : command.kind === "session.deletePivot" ? "pivotTable.error.deleteFailed" : "pivotTable.error.fieldUpdateFailed";
    const report = (key: UiMessageKey) => {if (strict) throw new Error(t(key)); setFailure({owner, key}); return false;};
    try {
      const outcome = await queue(command, next => session.execute(next));
      if (active.current !== owner) return false;
      if (outcome.status === "rejected" && outcome.code !== "canceled") return report(
        outcome.code === "invalidPivotGrouping" && command.kind === "session.editPivotGrouping" && command.edit.kind === "numeric"
          ? "pivotTable.error.invalidNumericGrouping" : outcome.code === "invalidPivotMeasureCaption" ? "pivotTable.error.invalidCaption" : outcome.code === "invalidPivotMeasureFormat" ? "pivotTable.error.invalidNumberFormat" : outcome.code === "duplicatePivotMeasureCaption" ? "pivotTable.error.duplicateCaption" : errorKey);
      return outcome.status === "committed";
    } catch (error) {
      if (strict) throw error instanceof Error && error.message ? error : new Error(t(errorKey));
      if (active.current === owner) setFailure({owner, key: errorKey});
      return false;
    } finally {if (!strict && active.current === owner) {busy.current = null; setPending(null);}}
  };
  const fieldCommand = (command: WorkbookPivotEditorCommand) => run(command, true);
  const drag = useWorkbookPivotFieldPointer(session, pivotId, !!model?.enabled && pending !== owner && !readFailed, run);
  if (unavailable) return null;
  const title = t("pivotTable.fieldListTitle");
  const sheetName = model ? snapshot.workbook.sheets.find(sheet => sheet.id === model!.sheetId)?.name ?? model.sheetId : "";
  return <UiLanguageProvider displayLanguage={displayLanguage}><PanelShell label={title} title={title} testId="workbook-pivot-panel" busy={pending === owner}
    target={model ? t("inspector.target", {name: model.report.name, sheet: sheetName}) : undefined} onClose={onClose} onCollapse={onCollapse}
    alerts={readFailed ? <InlineError className="px-3 py-2">{t("pivotTable.error.fieldUpdateFailed")}</InlineError>
      : failure?.owner === owner ? <InlineError className="px-3 py-2">{t(failure.key)}</InlineError> : null}>
    <div ref={drag.panel as RefObject<HTMLDivElement | null>} className="flex min-h-0 flex-1 flex-col">
    {model ? <fieldset key={pivotId} disabled={!model.enabled || pending === owner} className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto p-3">
        <PivotNameField model={model} run={run} displayLanguage={displayLanguage} />
        <div className="flex flex-wrap gap-2">
          <Button size="sm" disabled={!model.refreshCommand} onClick={() => void run(model!.refreshCommand)}>{t("pivotTable.refresh")}</Button>
          <Button size="sm" disabled={!model.refreshAllCommand} onClick={() => void run(model!.refreshAllCommand)}>{t("pivotTable.refreshAll")}</Button>
          <Button size="sm" variant="danger-subtle" disabled={!model.deleteCommand} onClick={() => void run(model!.deleteCommand)}>{t("pivotTable.delete")}</Button>
        </div>
        {model.retained?.sourceChanged ? <p role="status" className="text-caption text-warning">{t("pivotTable.sourceChanged")}</p> : null}
        <WorkbookPivotPlacementControls placement={model.placement} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPlacementControls placement={model.placement} duplicate={{target: model.duplicateTarget, name: model.duplicateName, anchor: model.duplicateAnchor}} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookInsertChartButton session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage}
          onOutcome={result => {if (result.status === "rejected") setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"});}}
          onError={() => setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"})} />
        <WorkbookInsertSlicerControls session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage} />
        <WorkbookPivotSourceControls settings={model.sourceSettings} pivotId={pivotId} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPresentationControls presentation={model.presentation} onCommand={command => void run(command)} displayLanguage={displayLanguage} />
        <Field label={t("pivotTable.searchFields")}><TextInput type="search" value={query} onChange={event => setQuery(event.target.value)} /></Field>
        <PanelSection title={t("pivotTable.availableFields")}>
          {model.fields.filter(field => field.name.toLocaleLowerCase().includes(query.toLocaleLowerCase())).map(field => <div key={field.id} className="flex items-center gap-2" data-testid={`workbook-pivot-field-${field.id}`}>
            <IconButton size="sm" className="cursor-grab touch-none" label={`${t("pivotTable.addTo")} ${field.name}`} data-testid={`pivot-drag-field-${field.id}`} onPointerDown={event => drag.begin(event, {kind: "field", fieldId: field.id})}><DragHandleIcon /></IconButton>
            <span className="min-w-0 flex-1 truncate text-control">{field.name}</span>
            <Select className="max-w-36" value="" aria-label={`${t("pivotTable.addTo")} ${field.name}`}
              onChange={event => void run(field.addCommands.find(option => option.area === event.target.value)?.command ?? null)}>
              <option value="">{t("pivotTable.addTo")}</option>
              {field.addCommands.map(option => <option key={option.area} value={option.area} disabled={!option.command}>{t(option.addsAnotherMeasure ? "pivotTable.addAnotherValue" : labels[option.area])}</option>)}
            </Select>
          </div>)}
        </PanelSection>
        {model.areas.map(area => {
          const dropActive = !!drag.dropTarget?.startsWith(`${area.area}:`);
          return <section key={area.area} aria-label={t(labels[area.area])} data-testid={`workbook-pivot-area-${area.area}`} data-pivot-drop-area={area.area} data-pivot-drop-active={dropActive || undefined}
            className={cx("flex flex-col gap-2 rounded-control border border-border p-2", dropActive && "outline-2 outline-accent")}>
          <h3 className="text-control font-semibold text-fg">{t(labels[area.area])}</h3>
          {area.items.length ? area.items.map(item => <div key={item.id} className="flex flex-wrap items-center gap-1 rounded-control bg-surface-muted p-1" data-testid={`workbook-pivot-item-${item.id}`} data-pivot-drop-item={item.id}>
            <div className="flex w-full items-center gap-1">
              <IconButton size="sm" className="cursor-grab touch-none" label={`${t("pivotTable.moveTo")} ${item.name}`} data-testid={`pivot-drag-item-${item.id}`} onPointerDown={event => drag.begin(event, {kind: "item", area: area.area, itemId: item.id})}><DragHandleIcon /></IconButton>
              <span className="min-w-0 flex-1 truncate text-control">{item.name}</span>
              {area.area === "values" ? <WorkbookPivotMeasureControls key={`${model!.pivotId}:${item.id}`} measure={model!.measures.find(measure => measure.id === item.id)!} label={item.name}
                numberFormatSettings={model!.numberFormatSettings} session={session} pivotId={pivotId} onCommand={run} onFieldCommand={fieldCommand} displayLanguage={displayLanguage} /> : null}
            </div>
            <Select value="" className="min-w-0 flex-1" aria-label={`${t("pivotTable.moveTo")} ${item.name}`}
              onChange={event => void run(item.moveCommands.find(option => option.area === event.target.value)?.command ?? null)}>
              <option value="">{t("pivotTable.moveTo")}</option>
              {item.moveCommands.map(option => <option key={option.area} value={option.area} disabled={!option.command}>{t(labels[option.area])}</option>)}
            </Select>
            <IconButton size="sm" label={t("pivotTable.moveUp")} disabled={!item.moveEarlierCommand} onClick={() => void run(item.moveEarlierCommand)}><MoveUpIcon /></IconButton>
            <IconButton size="sm" label={t("pivotTable.moveDown")} disabled={!item.moveLaterCommand} onClick={() => void run(item.moveLaterCommand)}><MoveDownIcon /></IconButton>
            <IconButton size="sm" label={t("pivotTable.removeField", {label: item.name})} disabled={!item.removeCommand} onClick={() => void run(item.removeCommand)}><CloseIcon /></IconButton>
            {item.manualGroupingAvailable ? <WorkbookPivotManualGroupingControls session={session} pivotId={pivotId} fieldId={item.fieldId} label={item.name} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
            {item.numericGrouping ? <WorkbookPivotNumericGroupingControls session={session} pivotId={model!.report.id} grouping={item.numericGrouping} fieldId={item.fieldId} label={item.name} owner={owner} onCommand={run} displayLanguage={displayLanguage} /> : null}
            {item.dateGrouping ? <Field className="w-full" label={t("pivotTable.dateGroupingFor", {label: item.name})}>
              <Select data-testid={`workbook-pivot-date-grouping-${item.fieldId}`} value={item.dateGrouping.selectedKey}
                onChange={event => void run(item.dateGrouping!.options.find(option => option.key === event.target.value)?.command ?? null)}>
                {item.dateGrouping.options.map(option => <option key={option.key} value={option.key} disabled={!option.command}>{t(`pivotTable.dateGrouping.${option.key}`)}</option>)}
              </Select>
            </Field> : null}
            {area.area === "rows" || area.area === "columns" ? model!.axisFields.filter(field => field.sourceFieldId === item.fieldId).map(field => <WorkbookPivotAxisPresentationControls key={field.id} session={session} pivotId={pivotId} fieldId={field.id} label={field.label} onCommand={run} displayLanguage={displayLanguage} />) : null}
            {area.area === "rows" || area.area === "columns" ? model!.axisFields.filter(field => field.sourceFieldId === item.fieldId).map(field => <WorkbookPivotAxisFilterControls key={field.id} session={session} pivotId={pivotId} fieldId={field.id} label={field.label} owner={owner} onCommand={run} displayLanguage={displayLanguage} />) : null}
            {area.area === "filters" ? <WorkbookPivotItemFilterControls session={session} pivotId={pivotId} filterId={item.id} onCommand={run} displayLanguage={displayLanguage} /> : null}
          </div>) : <p className="text-caption text-fg-muted">{t("pivotTable.noFields")}</p>}
        </section>;
        })}
    </fieldset> : null}
    </div>
  </PanelShell></UiLanguageProvider>;
}
