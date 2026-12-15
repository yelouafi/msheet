import {ChevronDownIcon, FilterIcon} from "./icons";
import {useEffect, useId, useMemo, useRef, useState} from "react";
import {createPortal} from "react-dom";
import {isWorkbookPivotReportFilterSelectionCurrent, getWorkbookPivotReportFilterMenu, type WorkbookSession, type WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import type {WorkbookPivotReportFilterOverlayViewModel} from "./spreadsheet-ui-renderer";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {Button} from "./kit/Button";
import {TextInput} from "./kit/inputs";
import {Popover} from "./kit/Popover";
import {takePivotFieldMenuRequest, usePivotFieldMenuRequest} from "./pivot-field-menu-request";
type MenuModel = NonNullable<ReturnType<typeof getWorkbookPivotReportFilterMenu>>;
type Open = {id: string; owner: WorkbookSession; workbook: WorkbookSessionSnapshot["workbook"]; selection: Pick<WorkbookSessionSnapshot, "activeSheetId" | "selection">; model: MenuModel; trigger: HTMLButtonElement; pending: boolean};

export function WorkbookPivotReportFilterOverlay({models, snapshot, session, displayLanguage, onError}: {
  models: readonly WorkbookPivotReportFilterOverlayViewModel[]; snapshot: WorkbookSessionSnapshot; session: WorkbookSession;
  displayLanguage?: DisplayLanguageSetting; onError(error: unknown): void;
}) {
  const {t} = getUiStrings(displayLanguage), prefix = useId(), [open, setOpen] = useState<Open | null>(null);
  const current = useRef(open); current.current = open;
  const active = open?.owner === session && (open.workbook === snapshot.workbook || open.pending)
    && isWorkbookPivotReportFilterSelectionCurrent(snapshot, open.selection, open.model.target?.pivotId ?? "")
    ? models.find(model => model.id === open.id && model.readModel.enabled) : undefined;
  useEffect(() => {if (open && !active) {current.current = null; setOpen(null);}}, [open, active]);
  const close = (restore: boolean) => {
    if (current.current !== open) return;
    current.current = null; setOpen(null);
    if (restore && open?.owner === session && open.trigger.isConnected) open.trigger.focus({preventScroll: true});
  };
  const show = (anchor: WorkbookPivotReportFilterOverlayViewModel, trigger: HTMLButtonElement) => {
    try {
      const snapshot = session.snapshot(), menu = getWorkbookPivotReportFilterMenu(snapshot, anchor.readModel.pivotId, anchor.readModel.filterId);
      if (menu) {const next = {id: anchor.id, owner: session, workbook: snapshot.workbook, selection: {activeSheetId: snapshot.activeSheetId, selection: snapshot.selection}, model: menu, trigger, pending: false};
        current.current = next; setOpen(next);}
    } catch (error) {onError(error);}
  };
  // The field list's "filter in the grid" link: open the requested report filter's menu once its button is drawn.
  const request = usePivotFieldMenuRequest(session);
  useEffect(() => {
    const anchor = request?.filterId && models.find(model => model.readModel.pivotId === request.pivotId && model.readModel.filterId === request.filterId && model.readModel.enabled);
    const button = anchor && document.getElementById(`${prefix}-${anchor.readModel.pivotId}-${anchor.readModel.filterId}`);
    if (anchor && button instanceof HTMLButtonElement) {takePivotFieldMenuRequest(request!); show(anchor, button);}
  });
  return <>{models.map(anchor => {
    const model = anchor.readModel;
    return <div key={anchor.id} style={{position: "absolute", ...anchor.paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 3}}>
      <button id={`${prefix}-${model.pivotId}-${model.filterId}`} type="button" disabled={!model.enabled}
        data-testid={`pivot-table-filter-anchor-${model.filterId}`} data-filter-active={model.filtered}
        aria-label={t("pivotTable.filterField", {label: model.label})} title={t("pivotTable.filterField", {label: model.label})} aria-haspopup="dialog" aria-expanded={open?.id === anchor.id && !!active}
        className="absolute flex items-center justify-center border border-fg-muted bg-surface text-accent hover:bg-accent-subtle disabled:opacity-40"
        style={{...anchor.buttonRect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
        onClick={event => {event.stopPropagation(); if (open?.id === anchor.id) close(false); else show(anchor, event.currentTarget);}}>{model.filtered ? <FilterIcon /> : <ChevronDownIcon />}</button>
    </div>;
  })}
    {open && active ? <ReportFilterMenu key={open.id} open={open} displayLanguage={displayLanguage} close={close}
      apply={async memberIndices => {
        if (!open.model.target || current.current !== open || open.owner !== session || open.pending || session.snapshot().workbook !== open.workbook) return;
        open.pending = true;
        try {
          const result = await session.execute({...open.model.target, edit: {kind: "members", memberIndices}});
          if (result.status === "rejected") throw Error(result.message);
          close(true);
        } finally {open.pending = false;}
      }} /> : null}
  </>;
}

function ReportFilterMenu({open, displayLanguage, close, apply}: {
  open: Open; displayLanguage?: DisplayLanguageSetting;
  close(restore: boolean): void; apply(memberIndices: number[]): Promise<void>;
}) {
  const {t} = getUiStrings(displayLanguage), model = open.model, trigger = useMemo(() => ({current: open.trigger}), [open.trigger]);
  const [selected, setSelected] = useState(() => new Set(model.members.flatMap((member, index) => member.selected ? [index] : [])));
  const [search, setSearch] = useState(""), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const dirty = model.members.some((member, index) => member.selected !== selected.has(index));
  const submit = async (indices: number[]) => {
    if (busy) return;
    setBusy(true); setError(undefined);
    try {await apply(indices);} catch {setError(t("pivotTable.error.fieldUpdateFailed"));} finally {setBusy(false);}
  };
  // A kit Popover dialog anchored to the report-filter button (placed from the renderer's view model), on the body so
  // the grid's stacking and clipping do not apply; it follows the button as the grid re-renders.
  return createPortal(<Popover open anchorRef={trigger} dialog label={t("pivotTable.filterTitle", {label: model.fieldName})} testId="pivot-table-filter-menu"
    className="w-72.5" onClose={() => close(false)} onReturnFocus={() => {if (open.trigger.isConnected) open.trigger.focus();}}>
    <fieldset disabled={busy} className="flex flex-col gap-2 p-2 text-body">
      <h2 className="font-semibold">{t("pivotTable.filterTitle", {label: model.fieldName})}</h2>
      <TextInput data-testid="pivot-table-filter-search" aria-label={t("pivotTable.filterSearch", {label: model.fieldName})}
        placeholder={t("pivotTable.filterSearchPlaceholder")} value={search} onChange={event => setSearch(event.target.value)} />
      <label className="flex gap-2"><input type="checkbox" className="accent-accent" data-testid="pivot-table-filter-select-all" checked={selected.size === model.members.length}
        ref={node => {if (node) node.indeterminate = selected.size > 0 && selected.size < model.members.length;}}
        onChange={event => setSelected(event.target.checked ? new Set(model.members.map((_, index) => index)) : new Set())} />{t("pivotTable.filterSelectAll")}</label>
      <div className="max-h-48 overflow-auto overscroll-contain">{model.members.map((member, index) => {
        const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
        return label.toLocaleLowerCase().includes(search.toLocaleLowerCase()) ? <label key={member.key} data-testid={`pivot-table-filter-member-${index}`} className="flex min-h-7 items-center gap-2">
          <input type="checkbox" className="accent-accent" aria-label={label} checked={selected.has(index)}
            onChange={event => setSelected(current => {const next = new Set(current); if (event.target.checked) next.add(index); else next.delete(index); return next;})} />{label}
        </label> : null;
      })}</div>
      {error ? <p role="alert" className="text-danger">{error}</p> : null}
      <div className="flex justify-end gap-2">
        <Button size="sm" variant="primary" data-testid="pivot-table-filter-apply" disabled={!dirty || !model.target}
          onClick={() => void submit([...selected])}>{t("pivotTable.filterApply")}</Button>
        <Button size="sm" data-testid="pivot-table-filter-clear" disabled={!model.target || model.members.every(member => member.selected)}
          onClick={() => void submit(model.members.map((_, index) => index))}>{t("pivotTable.filterClear")}</Button>
        <Button size="sm" data-testid="pivot-table-filter-cancel" onClick={() => close(true)}>{t("pivotTable.filterCancel")}</Button>
      </div>
    </fieldset>
  </Popover>, document.body);
}
