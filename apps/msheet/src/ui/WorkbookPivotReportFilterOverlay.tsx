import {useEffect, useId, useLayoutEffect, useRef, useState} from "react";
import {createPortal} from "react-dom";
import {isWorkbookPivotReportFilterSelectionCurrent, getWorkbookPivotReportFilterMenu, type WorkbookSession, type WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import type {WorkbookPivotReportFilterOverlayViewModel} from "./spreadsheet-ui-renderer";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {usePopoverFocus} from "./use-popover-focus";
import {getDropdownOverlayMenuPosition} from "./overlay-menu-position";
type MenuModel = NonNullable<ReturnType<typeof getWorkbookPivotReportFilterMenu>>;
type Open = {id: string; owner: WorkbookSession; workbook: WorkbookSessionSnapshot["workbook"]; selection: Pick<WorkbookSessionSnapshot, "activeSheetId" | "selection">; model: MenuModel; trigger: HTMLButtonElement; pending: boolean};
const ownerId = "workbook-pivot-report-filter-menu";
const controlClass = "rounded border border-gray-300 px-2 py-1 text-sm disabled:opacity-40";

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
  return <>{models.map(anchor => {
    const model = anchor.readModel;
    return <div key={anchor.id} style={{position: "absolute", ...anchor.paneRect, overflow: "hidden", pointerEvents: "none", zIndex: 3}}>
      <button id={`${prefix}-${model.pivotId}-${model.filterId}`} type="button" disabled={!model.enabled}
        data-testid={`pivot-table-filter-anchor-${model.filterId}`} data-filter-active={model.filtered}
        aria-label={t("pivotTable.filterField", {label: model.label})} aria-haspopup="dialog" aria-expanded={open?.id === anchor.id && !!active}
        className="absolute flex items-center justify-center border border-gray-400 bg-white text-green-800 hover:bg-green-50 disabled:opacity-40"
        style={{...anchor.buttonRect, pointerEvents: "auto"}} onPointerDown={event => event.stopPropagation()}
        onClick={event => {
          event.stopPropagation(); if (open?.id === anchor.id) {close(false); return;}
          try {
            const snapshot = session.snapshot(), menu = getWorkbookPivotReportFilterMenu(snapshot, model.pivotId, model.filterId);
            if (menu) {const next = {id: anchor.id, owner: session, workbook: snapshot.workbook, selection: {activeSheetId: snapshot.activeSheetId, selection: snapshot.selection}, model: menu, trigger: event.currentTarget, pending: false};
              current.current = next; setOpen(next);}
          } catch (error) {onError(error);}
        }}><span aria-hidden="true">{model.filtered ? "⏷•" : "⏷"}</span></button>
    </div>;
  })}
    {open && active ? <ReportFilterMenu key={open.id} open={open} anchor={active} displayLanguage={displayLanguage} close={close}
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

function ReportFilterMenu({open, anchor, displayLanguage, close, apply}: {
  open: Open; anchor: WorkbookPivotReportFilterOverlayViewModel; displayLanguage?: DisplayLanguageSetting;
  close(restore: boolean): void; apply(memberIndices: number[]): Promise<void>;
}) {
  const {t} = getUiStrings(displayLanguage), menu = useRef<HTMLDivElement>(null), model = open.model;
  const [selected, setSelected] = useState(() => new Set(model.members.flatMap((member, index) => member.selected ? [index] : [])));
  const [search, setSearch] = useState(""), [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const [position, setPosition] = useState({left: 0, top: 0});
  const dirty = model.members.some((member, index) => member.selected !== selected.has(index));
  const {closeAndRestoreFocus} = usePopoverFocus({ownerId, onClose: () => close(false), onReturnFocus: () => {if (open.trigger.isConnected) open.trigger.focus();}});
  useLayoutEffect(() => {
    const update = () => setPosition(getDropdownOverlayMenuPosition({triggerRect: open.trigger.getBoundingClientRect(), menuRect: menu.current?.getBoundingClientRect(),
      fallbackSize: {width: 290, height: 320}, viewportSize: {width: window.innerWidth, height: window.innerHeight}, gap: 3}));
    update(); window.addEventListener("resize", update); window.addEventListener("scroll", update, true);
    return () => {window.removeEventListener("resize", update); window.removeEventListener("scroll", update, true);};
  }, [anchor, open]);
  useEffect(() => {
    const outside = (event: PointerEvent) => {if (event.target instanceof Node && !menu.current?.contains(event.target) && !open.trigger.contains(event.target)) close(false);};
    document.addEventListener("pointerdown", outside); return () => document.removeEventListener("pointerdown", outside);
  }, [close, open]);
  const submit = async (indices: number[]) => {
    if (busy) return;
    setBusy(true); setError(undefined);
    try {await apply(indices);} catch {setError(t("pivotTable.error.fieldUpdateFailed"));} finally {setBusy(false);}
  };
  return createPortal(<div ref={menu} role="dialog" aria-label={t("pivotTable.filterTitle", {label: model.fieldName})}
    data-testid="pivot-table-filter-menu" data-menu-owned-by={ownerId}
    className="fixed z-[70] w-[290px] max-h-[calc(100vh-16px)] overflow-auto rounded border border-gray-300 bg-white p-2 shadow-lg" style={position}>
    <fieldset disabled={busy} className="flex flex-col gap-2">
      <h2 className="font-semibold">{t("pivotTable.filterTitle", {label: model.fieldName})}</h2>
      <input className={controlClass} data-testid="pivot-table-filter-search" aria-label={t("pivotTable.filterSearch", {label: model.fieldName})}
        placeholder={t("pivotTable.filterSearchPlaceholder")} value={search} onChange={event => setSearch(event.target.value)} />
      <label className="flex gap-2 text-sm"><input type="checkbox" data-testid="pivot-table-filter-select-all" checked={selected.size === model.members.length}
        ref={node => {if (node) node.indeterminate = selected.size > 0 && selected.size < model.members.length;}}
        onChange={event => setSelected(event.target.checked ? new Set(model.members.map((_, index) => index)) : new Set())} />{t("pivotTable.filterSelectAll")}</label>
      <div className="max-h-48 overflow-auto overscroll-contain">{model.members.map((member, index) => {
        const label = member.label === null ? t("pivotTable.filterBlank") : member.label || t("pivotTable.filterEmptyString");
        return label.toLocaleLowerCase().includes(search.toLocaleLowerCase()) ? <label key={member.key} data-testid={`pivot-table-filter-member-${index}`} className="flex min-h-7 items-center gap-2 text-sm">
          <input type="checkbox" aria-label={label} checked={selected.has(index)}
            onChange={event => setSelected(current => {const next = new Set(current); if (event.target.checked) next.add(index); else next.delete(index); return next;})} />{label}
        </label> : null;
      })}</div>
      {error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}
      <div className="flex justify-end gap-2">
        <button type="button" className={controlClass} data-testid="pivot-table-filter-apply" disabled={!dirty || !model.target}
          onClick={() => void submit([...selected])}>{t("pivotTable.filterApply")}</button>
        <button type="button" className={controlClass} data-testid="pivot-table-filter-clear" disabled={!model.target || model.members.every(member => member.selected)}
          onClick={() => void submit(model.members.map((_, index) => index))}>{t("pivotTable.filterClear")}</button>
        <button type="button" className={controlClass} data-testid="pivot-table-filter-cancel" onClick={closeAndRestoreFocus}>{t("pivotTable.filterCancel")}</button>
      </div>
    </fieldset>
  </div>, document.body);
}
