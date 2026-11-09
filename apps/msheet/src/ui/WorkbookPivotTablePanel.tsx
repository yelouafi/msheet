import {useWorkbookPivotFieldPointer} from "./use-workbook-pivot-field-pointer";
import {WorkbookInsertChartButton} from "./WorkbookInsertChartButton";
import {WorkbookInsertSlicerControls} from "./WorkbookInsertSlicerControls";
import {WorkbookPivotSourceControls} from "./WorkbookPivotSourceControls";
import {WorkbookPivotPlacementControls} from "./WorkbookPivotPlacementControls";
import {PIVOT_AREA_LABELS as labels, WorkbookPivotAreaItem} from "./WorkbookPivotAreaItem";
import {WorkbookPivotPresentationControls} from "./WorkbookPivotPresentationControls";
import {useEffect, useMemo, useRef, useState, useSyncExternalStore, type RefObject} from "react";
import {getWorkbookPivotEditorReadModel, getWorkbookPivotFieldMenuLocation, type WorkbookPivotEditorCommand, type WorkbookPivotEditorReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {DragHandleIcon} from "./icons";
import {Button, IconButton} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {TextInput} from "./kit/inputs";
import {PanelShell} from "./kit/PanelShell";
import {cx} from "./kit/class-names";
import {UiLanguageProvider} from "./kit/ui-language";
import {useCommitField, useDraftBase} from "./kit/use-commit-field";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {createPanelCommandQueue} from "./panel-command-queue";
import {requestPivotFieldMenu} from "./pivot-field-menu-request";
import type {DisplayLanguageSetting} from "./display-language";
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
export function WorkbookPivotTablePanel({session, pivotId, displayLanguage, onClose, onTargetLost = onClose, onCollapse = onClose, onNotice}: {
  session: WorkbookSession; pivotId: string; displayLanguage?: DisplayLanguageSetting; onClose: () => void;
  /** The report is gone (deleted, removed by undo, or its sheet hidden). Defaults to `onClose`. */
  onTargetLost?: () => void;
  onCollapse?: () => void;
  /** Shows a notice in the message area (a filter link whose grid menu did not open); without it the panel shows it. */
  onNotice?: (text: string) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const owner = useMemo(() => ({session, pivotId}), [session, pivotId]);
  const active = useRef<typeof owner | null>(owner); active.current = owner;
  const busy = useRef<typeof owner | null>(null);
  const queue = useMemo(() => createPanelCommandQueue(() => session.snapshot().workbook.revision), [owner]);
  const [pending, setPending] = useState<typeof owner | null>(null), [failure, setFailure] = useState<{owner: typeof owner; key: UiMessageKey; label?: string}>();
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
        outcome.code === "wholeAxisUnsupported" ? "referenceField.wholeAxisUnsupported" : outcome.code === "invalidPivotGrouping" && command.kind === "session.editPivotGrouping" && command.edit.kind === "numeric"
          ? "pivotTable.error.invalidNumericGrouping" : outcome.code === "invalidPivotMeasureCaption" ? "pivotTable.error.invalidCaption" : outcome.code === "invalidPivotMeasureFormat" ? "pivotTable.error.invalidNumberFormat" : outcome.code === "duplicatePivotMeasureCaption" ? "pivotTable.error.duplicateCaption" : errorKey);
      return outcome.status === "committed";
    } catch (error) {
      if (strict) throw error instanceof Error && error.message ? error : new Error(t(errorKey));
      if (active.current === owner) setFailure({owner, key: errorKey});
      return false;
    } finally {if (!strict && active.current === owner) {busy.current = null; setPending(null);}}
  };
  const fieldCommand = (command: WorkbookPivotEditorCommand) => run(command, true);
  /** Filters are edited in the grid field menu (docs/ui-shell.md): select its cell, then open it there. */
  const openFilterMenu = async (area: "rows" | "columns" | "filters", itemId: string, label: string) => {
    const location = getWorkbookPivotFieldMenuLocation(session.snapshot(), pivotId, area, itemId);
    if (!location || location.hidden) return;
    setFailure(undefined);
    await session.selectCell(location.sheetId, location.cell);
    if (active.current === owner) requestPivotFieldMenu({session, pivotId, menuFieldId: location.menuFieldId, filterId: location.filterId}, () => {
      if (active.current !== owner) return;
      if (onNotice) onNotice(t("pivotTable.filterMenuLapsed", {label})); else setFailure({owner, key: "pivotTable.filterMenuLapsed", label});
    });
  };
  /** Why an item's filter link cannot open a grid menu, or null (session decides where the menu is and whether it shows). */
  const filterUnavailable = (area: "rows" | "columns" | "filters", itemId: string, label: string) => {
    const location = getWorkbookPivotFieldMenuLocation(snapshot, pivotId, area, itemId);
    return !location ? t("pivotTable.filterNotShown", {label}) : location.hidden === "row" ? t("pivotTable.filterNeedsHeaderRow", {label})
      : location.hidden === "column" ? t("pivotTable.filterNeedsHeaderColumn", {label}) : null;
  };
  const drag = useWorkbookPivotFieldPointer(session, pivotId, !!model?.enabled && pending !== owner && !readFailed, run);
  if (unavailable) return null;
  const title = t("pivotTable.fieldListTitle");
  const sheetName = model ? snapshot.workbook.sheets.find(sheet => sheet.id === model!.sheetId)?.name ?? model.sheetId : "";
  // The target line names the report (its identity while the name field holds a draft) and its source data; a report
  // without a resolvable source range shows its sheet instead.
  const sourceSheet = model?.sourceSettings.range ? snapshot.workbook.sheets.find(sheet => sheet.id === model!.sourceSettings.sheetId)?.name : undefined;
  const target = !model ? undefined : sourceSheet ? t("pivotTable.sourceTarget", {name: model.report.name, range:
    `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sourceSheet) ? sourceSheet : `'${sourceSheet.replace(/'/g, "''")}'`}!${model.sourceSettings.range}`})
    : t("inspector.target", {name: model.report.name, sheet: sheetName});
  return <UiLanguageProvider displayLanguage={displayLanguage}><PanelShell label={title} title={title} testId="workbook-pivot-panel" busy={pending === owner}
    target={target} onClose={onClose} onCollapse={onCollapse}
    alerts={readFailed ? <InlineError className="px-3 py-2">{t("pivotTable.error.fieldUpdateFailed")}</InlineError>
      : failure?.owner === owner ? <InlineError className="px-3 py-2">{t(failure.key, {label: failure.label ?? ""})}</InlineError> : null}>
    <div ref={drag.panel as RefObject<HTMLDivElement | null>} className="flex min-h-0 flex-1 flex-col">
    {model ? <fieldset key={pivotId} disabled={!model.enabled || pending === owner} className="flex min-h-0 flex-1 flex-col gap-3 overflow-y-auto p-3">
        <PivotNameField model={model} run={run} displayLanguage={displayLanguage} />
        <div className="flex flex-wrap gap-2">
          <Button size="sm" disabled={!model.refreshCommand} onClick={() => void run(model!.refreshCommand)}>{t("pivotTable.refresh")}</Button>
          <Button size="sm" disabled={!model.refreshAllCommand} onClick={() => void run(model!.refreshAllCommand)}>{t("pivotTable.refreshAll")}</Button>
          <Button size="sm" variant="danger-subtle" disabled={!model.deleteCommand} onClick={() => void run(model!.deleteCommand)}>{t("pivotTable.delete")}</Button>
        </div>
        {model.retained?.sourceChanged ? <p role="status" className="text-caption text-warning">{t("pivotTable.sourceChanged")}</p> : null}
        {/* Field list (bounded, so the areas stay in view) and the 2x2 areas right under it, as in Excel and Sheets. */}
        <TextInput type="search" className="shrink-0" value={query} aria-label={t("pivotTable.searchFields")} placeholder={t("pivotTable.searchFields")} onChange={event => setQuery(event.target.value)} />
        <div role="group" aria-label={t("pivotTable.availableFields")} data-testid="workbook-pivot-field-list" className="flex max-h-60 shrink-0 flex-col overflow-y-auto">
          {model.fields.filter(field => field.name.toLocaleLowerCase().includes(query.toLocaleLowerCase())).map(field => <div key={field.id} className="flex h-8 shrink-0 items-center gap-1" data-testid={`workbook-pivot-field-${field.id}`}>
            <IconButton size="sm" className="cursor-grab touch-none" label={`${t("pivotTable.addTo")} ${field.name}`} data-testid={`pivot-drag-field-${field.id}`} onPointerDown={event => drag.begin(event, {kind: "field", fieldId: field.id})}><DragHandleIcon /></IconButton>
            <Checkbox className="min-w-0 flex-1" checked={field.checked} disabled={!field.checkCommand}
              label={<span className="block truncate" title={field.name}>{field.name}</span>} onChange={() => void run(field.checkCommand)} />
            {field.placedIn.length ? <span className="shrink-0 pr-1 text-caption text-fg-muted">{field.placedIn.map(area => t(labels[area])).join(", ")}</span> : null}
          </div>)}
        </div>
        <div className="grid shrink-0 grid-cols-2 gap-2">{model.areas.map(area => {
          const dropActive = !!drag.dropTarget?.startsWith(`${area.area}:`);
          return <section key={area.area} aria-label={t(labels[area.area])} data-testid={`workbook-pivot-area-${area.area}`} data-pivot-drop-area={area.area} data-pivot-drop-active={dropActive || undefined}
            className={cx("flex min-w-0 flex-col gap-1 rounded-control border border-border p-1.5", dropActive && "outline-2 outline-accent")}>
          <h3 className="text-control font-semibold text-fg">{t(labels[area.area])}</h3>
          {area.items.length ? area.items.map(item => <WorkbookPivotAreaItem key={item.id} area={area.area} item={item} model={model!} session={session} owner={owner}
            run={run} fieldCommand={fieldCommand} onDragStart={event => drag.begin(event, {kind: "item", area: area.area, itemId: item.id})}
            onFilter={() => {if (area.area !== "values") void openFilterMenu(area.area, item.id, item.name);}}
            filterUnavailable={area.area !== "values" && model!.enabled ? filterUnavailable(area.area, item.id, item.name) : null} displayLanguage={displayLanguage} />)
            : <p className="truncate rounded-control border border-dashed border-border px-2 py-1 text-caption text-fg-muted">{t("pivotTable.dropHere")}</p>}
        </section>;
        })}</div>
        <WorkbookPivotPlacementControls placement={model.placement} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPlacementControls placement={model.placement} duplicate={{target: model.duplicateTarget, name: model.duplicateName, anchor: model.duplicateAnchor}} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookInsertChartButton session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage}
          onOutcome={result => {if (result.status === "rejected") setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"});}}
          onError={() => setFailure({owner, key: "pivotTable.error.fieldUpdateFailed"})} />
        <WorkbookInsertSlicerControls session={session} snapshot={snapshot} pivotId={pivotId} displayLanguage={displayLanguage} />
        <WorkbookPivotSourceControls settings={model.sourceSettings} pivotId={pivotId} owner={owner} picker={session} onCommand={run} displayLanguage={displayLanguage} />
        <WorkbookPivotPresentationControls presentation={model.presentation} onCommand={command => void run(command)} displayLanguage={displayLanguage} />
    </fieldset> : null}
    </div>
  </PanelShell></UiLanguageProvider>;
}
