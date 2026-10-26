import {ChevronDownIcon, FilterIcon, SortIcon} from "./icons";
import {useEffect, useId, useMemo, useRef, useState} from "react";
import {createPortal} from "react-dom";
import {getWorkbookPivotFieldMenuReadModel, type WorkbookSession, type WorkbookSessionSnapshot, type WorkbookPivotEditorCommand, type WorkbookPivotAxisFilterEdit} from "./spreadsheet-ui-session";
import type {WorkbookPivotFieldOverlayViewModel} from "./spreadsheet-ui-renderer";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {Button} from "./kit/Button";
import {Select, TextInput} from "./kit/inputs";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Popover} from "./kit/Popover";
import {takePivotFieldMenuRequest, usePivotFieldMenuRequest} from "./pivot-field-menu-request";
type MenuModel = NonNullable<ReturnType<typeof getWorkbookPivotFieldMenuReadModel>>;
type Open = {id: string; fieldId: string; owner: WorkbookSession; workbook: WorkbookSessionSnapshot["workbook"]; model: MenuModel; trigger: HTMLButtonElement; pending: {current: boolean}};
type Edit = Extract<WorkbookPivotAxisFilterEdit, {kind: "label" | "value" | "rank"}>;

export function WorkbookPivotFieldOverlay({models, snapshot, session, displayLanguage, onError}: {
  models: readonly WorkbookPivotFieldOverlayViewModel[]; snapshot: WorkbookSessionSnapshot; session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting; onError(error: unknown): void;
}) {
  const {t} = getUiStrings(displayLanguage), prefix = useId(), [open, setOpen] = useState<Open | null>(null);
  const currentOpen = useRef(open); currentOpen.current = open;
  const active = open?.owner === session && (open.workbook === snapshot.workbook || open.pending.current) ? models.find(model => model.id === open.id && model.readModel.enabled) : undefined;
  useEffect(() => {if (open && !active) {currentOpen.current = null; setOpen(null);}}, [open, active]);
  const close = (restore: boolean) => {if (currentOpen.current !== open) return; currentOpen.current = null; setOpen(null);
    if (restore && open?.owner === session && open.trigger.isConnected) open.trigger.focus({preventScroll: true});};
  const show = (anchor: WorkbookPivotFieldOverlayViewModel, trigger: HTMLButtonElement, fieldId: string) => {
    try {
      const current = session.snapshot(), model = getWorkbookPivotFieldMenuReadModel(current, anchor.readModel.pivotId, fieldId);
      if (model) {const next = {id: anchor.id, fieldId, owner: session, workbook: current.workbook, model, trigger, pending: {current: false}};
        currentOpen.current = next; setOpen(next);}
    } catch (error) {onError(error);}
  };
  // The field list's "filter in the grid" link: open the requested field's menu once its button is drawn.
  const request = usePivotFieldMenuRequest(session);
  useEffect(() => {
    const fieldId = request?.menuFieldId, anchor = fieldId && models.find(model => model.readModel.pivotId === request.pivotId && model.readModel.enabled
      && model.readModel.fields.some(field => field.id === fieldId));
    const button = anchor && document.getElementById(`${prefix}-${anchor.readModel.pivotId}-${anchor.readModel.row}-${anchor.readModel.col}`);
    if (anchor && button instanceof HTMLButtonElement) {takePivotFieldMenuRequest(request!); show(anchor, button, fieldId);}
  });
  return <>{models.map(anchor => {
    const model = anchor.readModel;
    return <div key={anchor.id} style={{position: "absolute", ...anchor.paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 3}}>
      <button id={`${prefix}-${model.pivotId}-${model.row}-${model.col}`} type="button" disabled={!model.enabled}
        data-testid={`pivot-table-field-header-anchor-${model.row}-${model.col}`} data-filter-active={model.filtered} data-sort-active={model.sorted}
        aria-label={t("pivotTable.filterField", {label: model.label})} title={t("pivotTable.filterField", {label: model.label})} aria-haspopup="dialog" aria-expanded={open?.id === anchor.id && !!active}
        className="absolute flex items-center justify-center border border-fg-muted bg-surface text-accent hover:bg-accent-subtle disabled:opacity-40"
        style={{...anchor.buttonRect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
        onClick={event => {event.stopPropagation(); if (open?.id === anchor.id) close(false); else show(anchor, event.currentTarget, model.fields[0]!.id);}}>
        {model.filtered ? <FilterIcon /> : model.sorted ? <SortIcon /> : <ChevronDownIcon />}
      </button>
    </div>;
  })}
    {open && active ? <FieldMenu key={`${open.id}:${open.fieldId}`} open={open} anchor={active} displayLanguage={displayLanguage} close={close}
      chooseField={fieldId => show(active, open.trigger, fieldId)}
      run={async command => {
        if (currentOpen.current !== open || open.owner !== session || open.pending.current || session.snapshot().workbook !== open.workbook) return false;
        open.pending.current = true;
        try {const result = await session.execute(command); if (result.status === "rejected") throw Error(result.message); close(true); return true;}
        finally {open.pending.current = false;}
      }} /> : null}
  </>;
}

/**
 * The pivot field menu: a kit Popover dialog anchored to the field header button (placed from the renderer's view
 * model), on the body so the grid's stacking and clipping do not apply; it follows the button as the grid re-renders.
 * A label, value or Top 10 filter opens a ModalDialog in its place: the popover hides (its drafts stay mounted) and
 * reopens, focusing its first control, when the dialog is cancelled.
 */
function FieldMenu({open, anchor, displayLanguage, close, chooseField, run}: {
  open: Open; anchor: WorkbookPivotFieldOverlayViewModel; displayLanguage?: DisplayLanguageSetting;
  close(restore: boolean): void; chooseField(fieldId: string): void; run(command: WorkbookPivotEditorCommand): Promise<boolean>;
}) {
  const {t} = getUiStrings(displayLanguage), model = open.model, filter = model.filter, trigger = useMemo(() => ({current: open.trigger}), [open.trigger]);
  const [selected, setSelected] = useState(() => new Set(filter.members.flatMap((member, index) => member.selected ? [index] : [])));
  const [search, setSearch] = useState(""), [dialog, setDialog] = useState<Edit | null>(null), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const dirty = filter.members.some((member, index) => member.selected !== selected.has(index));
  const submit = async (command: WorkbookPivotEditorCommand | null) => {
    if (!command || busy) return false;
    setBusy(true); setError(undefined);
    try {return await run(command);} catch (failure) {setError(failure instanceof Error ? failure.message : String(failure)); return false;}
    finally {setBusy(false);}
  };
  return createPortal(<>
    <Popover open={!dialog} keepMounted anchorRef={trigger} dialog label={t("pivotTable.filterTitle", {label: filter.fieldName})} testId="pivot-table-grid-field-menu"
      className="w-72.5" onClose={() => close(false)} onReturnFocus={() => {if (open.trigger.isConnected) open.trigger.focus();}}>
      <fieldset disabled={busy} className="flex flex-col gap-2 p-2 text-body">
        <div className="flex gap-1">{(["ascending", "descending"] as const).map(direction => <Button key={direction} size="sm"
          data-testid={`pivot-table-grid-sort-${direction}`} onClick={() => void submit(model.sort.options.find(option => option.key === `label:${direction}`)?.command ?? null)}>
          {t(direction === "ascending" ? "pivotTable.sortAscending" : "pivotTable.sortDescending")}</Button>)}</div>
        {anchor.readModel.fields.length > 1 ? <Select aria-label={t("pivotTable.sortField", {label: anchor.readModel.label})} value={open.fieldId} onChange={event => chooseField(event.target.value)}>
          {anchor.readModel.fields.map(field => <option key={field.id} value={field.id}>{field.label}</option>)}
        </Select> : null}
        <Select aria-label={t("pivotTable.labelFilters")} data-testid="pivot-table-grid-label-filter" value=""
          onChange={event => setDialog({kind: "label", ...filter.label, operator: event.target.value as typeof filter.label.operator})}>
          <option value="" disabled>{t("pivotTable.labelFilters")}</option>
          {filter.labelOperators.map(operator => <option key={operator} value={operator}>{t(`pivotTable.labelFilter.${operator}`)}</option>)}
        </Select>
        <Select aria-label={t("pivotTable.valueFilters")} data-testid="pivot-table-grid-value-filter" value="" disabled={!filter.measures.length}
          onChange={event => setDialog(event.target.value === "top10" ? {kind: "rank", ...filter.rank} : {kind: "value", ...filter.value, operator: event.target.value as typeof filter.value.operator})}>
          <option value="" disabled>{t("pivotTable.valueFilters")}</option>
          {filter.valueOperators.map(operator => <option key={operator} value={operator}>{t(`pivotTable.valueFilter.${operator}`)}</option>)}
          <option value="top10">{t("pivotTable.top10Filter")}</option>
        </Select>
        <Button size="sm" data-testid="pivot-table-grid-clear-filter" disabled={!filter.filters.length}
          onClick={() => void submit(filter.clearCommands.find(option => option.filterKind === "all")!.command)}>{t("pivotTable.filterClear")}</Button>
        {filter.filters.some(condition => condition.kind === "label") ? <p className="text-caption" data-testid="pivot-table-grid-label-filter-summary">
          {t("pivotTable.labelFilterActiveSummary", {operator: t(`pivotTable.labelFilter.${filter.label.operator}`), value: filter.label.value})}
        </p> : null}
        {filter.filters.some(condition => condition.kind === "value") ? <p className="text-caption" data-testid="pivot-table-grid-value-filter-summary">
          {t(filter.value.operator === "between" || filter.value.operator === "notBetween" ? "pivotTable.valueFilterRangeActiveSummary" : "pivotTable.valueFilterActiveSummary", {
            measure: filter.measures.find(measure => measure.id === filter.value.measureId)?.label ?? filter.value.measureId,
            operator: t(`pivotTable.valueFilter.${filter.value.operator}`), value: filter.value.value, secondValue: filter.value.secondValue,
          })}
        </p> : null}
        {filter.filters.some(condition => condition.kind === "rank") ? <p className="text-caption" data-testid="pivot-table-grid-rank-filter-summary">
          {t("pivotTable.rankFilterActiveSummary", {direction: t(`pivotTable.rankFilter.${filter.rank.direction}`), count: filter.rank.count,
            measure: filter.measures.find(measure => measure.id === filter.rank.measureId)?.label ?? filter.rank.measureId})}
        </p> : null}
        <TextInput data-testid="pivot-table-grid-filter-search" aria-label={t("pivotTable.filterSearch", {label: filter.fieldName})}
          placeholder={t("pivotTable.filterSearchPlaceholder")} value={search} onChange={event => setSearch(event.target.value)} />
        <label className="flex gap-2"><input type="checkbox" className="accent-accent" data-testid="pivot-table-grid-filter-select-all" checked={selected.size === filter.members.length}
          ref={node => {if (node) node.indeterminate = selected.size > 0 && selected.size < filter.members.length;}}
          onChange={event => setSelected(event.target.checked ? new Set(filter.members.map((_, index) => index)) : new Set())} />{t("pivotTable.filterSelectAll")}</label>
        <div className="max-h-48 overflow-auto overscroll-contain">{filter.members.map((member, index) => {
          const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
          return label.toLocaleLowerCase().includes(search.toLocaleLowerCase()) ? <label key={member.key} className="flex min-h-7 items-center gap-2">
            <input type="checkbox" className="accent-accent" aria-label={label} data-testid={`pivot-table-grid-filter-member-${index}`} checked={selected.has(index)}
              onChange={event => setSelected(current => {const next = new Set(current); if (event.target.checked) next.add(index); else next.delete(index); return next;})} />{label}
          </label> : null;
        })}</div>
        {error ? <p role="alert" className="text-danger">{error}</p> : null}
        <div className="flex justify-end gap-2">
          <Button size="sm" variant="primary" data-testid="pivot-table-grid-filter-apply" disabled={!dirty || !filter.target}
            onClick={() => {if (filter.target) void submit({...filter.target, edit: {kind: "members", memberIndices: [...selected]}});}}>{t("pivotTable.filterApply")}</Button>
          <Button size="sm" data-testid="pivot-table-grid-filter-cancel" onClick={() => close(true)}>{t("pivotTable.filterCancel")}</Button>
        </div>
      </fieldset>
    </Popover>
    {dialog ? <FilterDialog key={dialog.kind} initial={dialog} model={filter} displayLanguage={displayLanguage} busy={busy} error={error}
      cancel={() => setDialog(null)}
      apply={edit => filter.target ? submit({...filter.target, edit}) : Promise.resolve(false)} /> : null}
  </>, document.body);
}

/** A label, value or Top 10 filter: a ModalDialog whose Cancel and Escape return to the field menu. */
function FilterDialog({initial, model, displayLanguage, cancel, apply, busy, error}: {initial: Edit; model: MenuModel["filter"]; displayLanguage?: DisplayLanguageSetting;
  cancel(): void; apply(edit: Edit): Promise<boolean>; busy: boolean; error?: string}) {
  const {t} = getUiStrings(displayLanguage), dialog = useRef<ModalDialogHandle>(null), input = useRef<HTMLInputElement>(null), [edit, setEdit] = useState(initial);
  const update = (patch: Partial<Edit>) => setEdit(current => ({...current, ...patch}) as Edit);
  const kind = edit.kind, test = `pivot-table-${kind}-filter`;
  // The field menu reopens and focuses its first control itself, so the dialog returns focus nowhere.
  return <ModalDialog ref={dialog} title={t(`pivotTable.${kind}FilterTitle`, {label: model.fieldName})} size="sm" testId={`${test}-dialog`} busy={busy}
    initialFocusRef={input} onClose={cancel} onReturnFocus={() => {}} onSubmit={() => void apply(edit)}
    footer={<><Button disabled={busy} onClick={() => dialog.current?.close()}>{t("pivotTable.filterCancel")}</Button>
      <Button type="submit" variant="primary" disabled={busy} data-testid={`${test}-apply`}>{t("pivotTable.filterApply")}</Button></>}>
    <fieldset disabled={busy} className="mt-3 flex flex-col gap-2">
      {edit.kind !== "label" ? <label className="flex flex-col gap-1">{t("pivotTable.valueFilterMeasure")}
        <Select data-testid={`${test}-measure`} value={edit.measureId} onChange={event => update({measureId: event.target.value})}>
          {model.measures.map(measure => <option key={measure.id} value={measure.id}>{measure.label}</option>)}
        </Select></label> : null}
      {edit.kind === "rank" ? <>
        <Select aria-label={t("pivotTable.rankFilterDirection")} data-testid={`${test}-direction`} value={edit.direction}
          onChange={event => update({direction: event.target.value as "top" | "bottom"})}>
          {(["top", "bottom"] as const).map(direction => <option key={direction} value={direction}>{t(`pivotTable.rankFilter.${direction}`)}</option>)}
        </Select>
        <TextInput ref={input} aria-label={t("pivotTable.rankFilterCount")} data-testid={`${test}-count`} value={edit.count} onChange={event => update({count: event.target.value})} />
      </> : <>
        <Select aria-label={t("pivotTable.labelFilterOperator")} data-testid={`${test}-operator`} value={edit.operator}
          onChange={event => update({operator: event.target.value as typeof edit.operator})}>
          {(edit.kind === "label" ? model.labelOperators : model.valueOperators).map(operator => <option key={operator} value={operator}>{t(`pivotTable.${kind}Filter.${operator}` as Parameters<typeof t>[0])}</option>)}
        </Select>
        <TextInput ref={input} aria-label={t("pivotTable.labelFilterValue")} data-testid={`${test}-value`} value={edit.value} onChange={event => update({value: event.target.value})} />
        {edit.kind === "value" && (edit.operator === "between" || edit.operator === "notBetween") ? <TextInput aria-label={t("pivotTable.valueFilterMaximum")}
          data-testid={`${test}-second-value`} value={edit.secondValue ?? ""} onChange={event => update({secondValue: event.target.value})} /> : null}
      </>}
      {error ? <p role="alert" className="text-danger">{error}</p> : null}
    </fieldset>
  </ModalDialog>;
}
