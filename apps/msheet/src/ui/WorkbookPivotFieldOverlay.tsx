import {useEffect, useId, useLayoutEffect, useRef, useState} from "react";
import {createPortal} from "react-dom";
import {getWorkbookPivotFieldMenuReadModel, type WorkbookSession, type WorkbookSessionSnapshot, type WorkbookPivotEditorCommand, type WorkbookPivotAxisFilterEdit} from "./spreadsheet-ui-session";
import type {WorkbookPivotFieldOverlayViewModel} from "./spreadsheet-ui-renderer";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {usePopoverFocus} from "./use-popover-focus";
import {useModalFocus} from "./use-modal-focus";
import {getDropdownOverlayMenuPosition} from "./overlay-menu-position";
type MenuModel = NonNullable<ReturnType<typeof getWorkbookPivotFieldMenuReadModel>>;
type Open = {id: string; fieldId: string; owner: WorkbookSession; workbook: WorkbookSessionSnapshot["workbook"]; model: MenuModel; trigger: HTMLButtonElement; pending: {current: boolean}};
type Edit = Extract<WorkbookPivotAxisFilterEdit, {kind: "label" | "value" | "rank"}>;
const ownerId = "workbook-pivot-field-menu";
const controlClass = "rounded border border-gray-300 px-2 py-1 text-sm disabled:opacity-40";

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
  return <>{models.map(anchor => {
    const model = anchor.readModel;
    return <div key={anchor.id} style={{position: "absolute", ...anchor.paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 3}}>
      <button id={`${prefix}-${model.pivotId}-${model.row}-${model.col}`} type="button" disabled={!model.enabled}
        data-testid={`pivot-table-field-header-anchor-${model.row}-${model.col}`} data-filter-active={model.filtered} data-sort-active={model.sorted}
        aria-label={t("pivotTable.filterField", {label: model.label})} aria-haspopup="dialog" aria-expanded={open?.id === anchor.id && !!active}
        className="absolute flex items-center justify-center border border-gray-400 bg-white text-green-800 hover:bg-green-50 disabled:opacity-40"
        style={{...anchor.buttonRect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
        onClick={event => {event.stopPropagation(); if (open?.id === anchor.id) close(false); else show(anchor, event.currentTarget, model.fields[0]!.id);}}>
        <span aria-hidden="true">{model.filtered ? "⏷•" : model.sorted ? "↕" : "▾"}</span>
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

function FieldMenu({open, anchor, displayLanguage, close, chooseField, run}: {
  open: Open; anchor: WorkbookPivotFieldOverlayViewModel; displayLanguage?: DisplayLanguageSetting;
  close(restore: boolean): void; chooseField(fieldId: string): void; run(command: WorkbookPivotEditorCommand): Promise<boolean>;
}) {
  const {t} = getUiStrings(displayLanguage), menu = useRef<HTMLDivElement>(null), model = open.model, filter = model.filter;
  const [selected, setSelected] = useState(() => new Set(filter.members.flatMap((member, index) => member.selected ? [index] : [])));
  const [search, setSearch] = useState(""), [dialog, setDialog] = useState<Edit | null>(null), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const [position, setPosition] = useState({left: 0, top: 0});
  const dirty = filter.members.some((member, index) => member.selected !== selected.has(index));
  const {closeAndRestoreFocus} = usePopoverFocus({ownerId, onClose: () => close(false), onReturnFocus: () => {if (open.trigger.isConnected) open.trigger.focus();},
    escapeIgnoreSelector: '[data-workbook-pivot-filter-dialog]'});
  useLayoutEffect(() => {
    const update = () => setPosition(getDropdownOverlayMenuPosition({triggerRect: open.trigger.getBoundingClientRect(), menuRect: menu.current?.getBoundingClientRect(),
      fallbackSize: {width: 290, height: 410}, viewportSize: {width: window.innerWidth, height: window.innerHeight}, gap: 3}));
    update(); window.addEventListener("resize", update); window.addEventListener("scroll", update, true);
    return () => {window.removeEventListener("resize", update); window.removeEventListener("scroll", update, true);};
  }, [anchor, open, dialog]);
  useEffect(() => {
    const outside = (event: PointerEvent) => {if (!dialog && event.target instanceof Node && !menu.current?.contains(event.target) && !open.trigger.contains(event.target)) close(false);};
    document.addEventListener("pointerdown", outside); return () => document.removeEventListener("pointerdown", outside);
  }, [dialog, close, open]);
  const submit = async (command: WorkbookPivotEditorCommand | null) => {
    if (!command || busy) return false;
    setBusy(true); setError(undefined);
    try {return await run(command);} catch (failure) {setError(failure instanceof Error ? failure.message : String(failure)); return false;}
    finally {setBusy(false);}
  };
  return createPortal(<>
    <div ref={menu} role="dialog" aria-modal="true" aria-label={t("pivotTable.filterTitle", {label: filter.fieldName})} data-testid="pivot-table-grid-field-menu" data-menu-owned-by={ownerId}
      className="fixed z-[70] w-[290px] max-h-[calc(100vh-16px)] overflow-auto rounded border border-gray-300 bg-white p-2 shadow-lg"
      style={{...position, visibility: dialog ? "hidden" : undefined}}>
      <fieldset disabled={busy} className="flex flex-col gap-2">
        <div className="flex gap-1">{(["ascending", "descending"] as const).map(direction => <button key={direction} type="button" className={controlClass}
          data-testid={`pivot-table-grid-sort-${direction}`} onClick={() => void submit(model.sort.options.find(option => option.key === `label:${direction}`)?.command ?? null)}>
          {t(direction === "ascending" ? "pivotTable.sortAscending" : "pivotTable.sortDescending")}</button>)}</div>
        {anchor.readModel.fields.length > 1 ? <select aria-label={t("pivotTable.sortField", {label: anchor.readModel.label})} className={controlClass} value={open.fieldId} onChange={event => chooseField(event.target.value)}>
          {anchor.readModel.fields.map(field => <option key={field.id} value={field.id}>{field.label}</option>)}
        </select> : null}
        <select className={controlClass} aria-label={t("pivotTable.labelFilters")} data-testid="pivot-table-grid-label-filter" value=""
          onChange={event => setDialog({kind: "label", ...filter.label, operator: event.target.value as typeof filter.label.operator})}>
          <option value="" disabled>{t("pivotTable.labelFilters")}</option>
          {filter.labelOperators.map(operator => <option key={operator} value={operator}>{t(`pivotTable.labelFilter.${operator}`)}</option>)}
        </select>
        <select className={controlClass} aria-label={t("pivotTable.valueFilters")} data-testid="pivot-table-grid-value-filter" value="" disabled={!filter.measures.length}
          onChange={event => setDialog(event.target.value === "top10" ? {kind: "rank", ...filter.rank} : {kind: "value", ...filter.value, operator: event.target.value as typeof filter.value.operator})}>
          <option value="" disabled>{t("pivotTable.valueFilters")}</option>
          {filter.valueOperators.map(operator => <option key={operator} value={operator}>{t(`pivotTable.valueFilter.${operator}`)}</option>)}
          <option value="top10">{t("pivotTable.top10Filter")}</option>
        </select>
        <button type="button" className={controlClass} data-testid="pivot-table-grid-clear-filter" disabled={!filter.filters.length}
          onClick={() => void submit(filter.clearCommands.find(option => option.filterKind === "all")!.command)}>{t("pivotTable.filterClear")}</button>
        {filter.filters.some(condition => condition.kind === "label") ? <p className="text-xs" data-testid="pivot-table-grid-label-filter-summary">
          {t("pivotTable.labelFilterActiveSummary", {operator: t(`pivotTable.labelFilter.${filter.label.operator}`), value: filter.label.value})}
        </p> : null}
        {filter.filters.some(condition => condition.kind === "value") ? <p className="text-xs" data-testid="pivot-table-grid-value-filter-summary">
          {t(filter.value.operator === "between" || filter.value.operator === "notBetween" ? "pivotTable.valueFilterRangeActiveSummary" : "pivotTable.valueFilterActiveSummary", {
            measure: filter.measures.find(measure => measure.id === filter.value.measureId)?.label ?? filter.value.measureId,
            operator: t(`pivotTable.valueFilter.${filter.value.operator}`), value: filter.value.value, secondValue: filter.value.secondValue,
          })}
        </p> : null}
        {filter.filters.some(condition => condition.kind === "rank") ? <p className="text-xs" data-testid="pivot-table-grid-rank-filter-summary">
          {t("pivotTable.rankFilterActiveSummary", {direction: t(`pivotTable.rankFilter.${filter.rank.direction}`), count: filter.rank.count,
            measure: filter.measures.find(measure => measure.id === filter.rank.measureId)?.label ?? filter.rank.measureId})}
        </p> : null}
        <input className={controlClass} data-testid="pivot-table-grid-filter-search" aria-label={t("pivotTable.filterSearch", {label: filter.fieldName})}
          placeholder={t("pivotTable.filterSearchPlaceholder")} value={search} onChange={event => setSearch(event.target.value)} />
        <label className="flex gap-2 text-sm"><input type="checkbox" data-testid="pivot-table-grid-filter-select-all" checked={selected.size === filter.members.length}
          ref={node => {if (node) node.indeterminate = selected.size > 0 && selected.size < filter.members.length;}}
          onChange={event => setSelected(event.target.checked ? new Set(filter.members.map((_, index) => index)) : new Set())} />{t("pivotTable.filterSelectAll")}</label>
        <div className="max-h-48 overflow-auto overscroll-contain">{filter.members.map((member, index) => {
          const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
          return label.toLocaleLowerCase().includes(search.toLocaleLowerCase()) ? <label key={member.key} className="flex min-h-7 items-center gap-2 text-sm">
            <input type="checkbox" aria-label={label} data-testid={`pivot-table-grid-filter-member-${index}`} checked={selected.has(index)}
              onChange={event => setSelected(current => {const next = new Set(current); if (event.target.checked) next.add(index); else next.delete(index); return next;})} />{label}
          </label> : null;
        })}</div>
        {error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}
        <div className="flex justify-end gap-2">
          <button type="button" className={controlClass} data-testid="pivot-table-grid-filter-apply" disabled={!dirty || !filter.target}
            onClick={() => {if (filter.target) void submit({...filter.target, edit: {kind: "members", memberIndices: [...selected]}});}}>{t("pivotTable.filterApply")}</button>
          <button type="button" className={controlClass} data-testid="pivot-table-grid-filter-cancel" onClick={closeAndRestoreFocus}>{t("pivotTable.filterCancel")}</button>
        </div>
      </fieldset>
    </div>
    {dialog ? <FilterDialog key={dialog.kind} initial={dialog} model={filter} displayLanguage={displayLanguage} busy={busy} error={error}
      cancel={() => {setDialog(null); window.requestAnimationFrame(() => menu.current?.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus());}}
      apply={edit => filter.target ? submit({...filter.target, edit}) : Promise.resolve(false)} /> : null}
  </>, document.body);
}

function FilterDialog({initial, model, displayLanguage, cancel, apply, busy, error}: {initial: Edit; model: MenuModel["filter"]; displayLanguage?: DisplayLanguageSetting;
  cancel(): void; apply(edit: Edit): Promise<boolean>; busy: boolean; error?: string}) {
  const {t} = getUiStrings(displayLanguage), root = useRef<HTMLDivElement>(null), input = useRef<HTMLInputElement>(null), [edit, setEdit] = useState(initial);
  useModalFocus({containerRef: root, initialFocusRef: input, onClose: cancel, onReturnFocus: () => {}});
  const update = (patch: Partial<Edit>) => setEdit(current => ({...current, ...patch}) as Edit);
  const kind = edit.kind, test = `pivot-table-${kind}-filter`;
  return <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/20" data-workbook-pivot-filter-dialog="true">
    <div ref={root} role="dialog" aria-modal="true" aria-label={t(`pivotTable.${kind}FilterTitle`, {label: model.fieldName})} data-testid={`${test}-dialog`}
      className="w-80 rounded border border-gray-300 bg-white p-4 shadow-lg">
      <form onSubmit={event => {event.preventDefault(); void apply(edit);}}><fieldset disabled={busy} className="flex flex-col gap-2">
        <h2 className="font-semibold">{t(`pivotTable.${kind}FilterTitle`, {label: model.fieldName})}</h2>
        {edit.kind !== "label" ? <label className="flex flex-col gap-1 text-sm">{t("pivotTable.valueFilterMeasure")}
          <select className={controlClass} data-testid={`${test}-measure`} value={edit.measureId} onChange={event => update({measureId: event.target.value})}>
            {model.measures.map(measure => <option key={measure.id} value={measure.id}>{measure.label}</option>)}
          </select></label> : null}
        {edit.kind === "rank" ? <>
          <select className={controlClass} aria-label={t("pivotTable.rankFilterDirection")} data-testid={`${test}-direction`} value={edit.direction}
            onChange={event => update({direction: event.target.value as "top" | "bottom"})}>
            {(["top", "bottom"] as const).map(direction => <option key={direction} value={direction}>{t(`pivotTable.rankFilter.${direction}`)}</option>)}
          </select>
          <input ref={input} className={controlClass} aria-label={t("pivotTable.rankFilterCount")} data-testid={`${test}-count`} value={edit.count} onChange={event => update({count: event.target.value})} />
        </> : <>
          <select className={controlClass} aria-label={t("pivotTable.labelFilterOperator")} data-testid={`${test}-operator`} value={edit.operator}
            onChange={event => update({operator: event.target.value as typeof edit.operator})}>
            {(edit.kind === "label" ? model.labelOperators : model.valueOperators).map(operator => <option key={operator} value={operator}>{t(`pivotTable.${kind}Filter.${operator}` as Parameters<typeof t>[0])}</option>)}
          </select>
          <input ref={input} className={controlClass} aria-label={t("pivotTable.labelFilterValue")} data-testid={`${test}-value`} value={edit.value} onChange={event => update({value: event.target.value})} />
          {edit.kind === "value" && (edit.operator === "between" || edit.operator === "notBetween") ? <input className={controlClass} aria-label={t("pivotTable.valueFilterMaximum")}
            data-testid={`${test}-second-value`} value={edit.secondValue ?? ""} onChange={event => update({secondValue: event.target.value})} /> : null}
        </>}
        {error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}
        <div className="flex justify-end gap-2"><button type="button" className={controlClass} onClick={cancel}>{t("pivotTable.filterCancel")}</button>
          <button type="submit" className={controlClass} data-testid={`${test}-apply`}>{t("pivotTable.filterApply")}</button></div>
      </fieldset></form>
    </div>
  </div>;
}
