import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookStructuralReadModel, getWorkbookCellShiftReadModel, getWorkbookOutlineReadModel, type WorkbookSession, type WorkbookSessionCommand} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const labels = {
  row: {group: "contextMenu.groupRows", ungroup: "contextMenu.ungroupRows", insertBefore: "contextMenu.insertRowsAbove", insertAfter: "contextMenu.insertRowsBelow", delete: "contextMenu.deleteRows", hide: "contextMenu.hideRows", show: "contextMenu.showHiddenRows"},
  column: {group: "contextMenu.groupColumns", ungroup: "contextMenu.ungroupColumns", insertBefore: "contextMenu.insertColumnsLeft", insertAfter: "contextMenu.insertColumnsRight", delete: "contextMenu.deleteColumns", hide: "contextMenu.hideColumns", show: "contextMenu.showHiddenColumns"},
} as const satisfies Record<string, Record<string, UiMessageKey>>;

export function WorkbookStructuralControls({session, displayLanguage, onOutcome, onError, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome(result: WorkbookInteractionResult): void; onError(error: unknown): void; returnFocusToGrid(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookStructuralReadModel(snapshot);
  const cellShifts = getWorkbookCellShiftReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), mounted = useRef(true), pending = useRef(false);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const [cellsOpen, setCellsOpen] = useState(false);
  const cellsTrigger = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (cellsOpen && cellShifts.canCheck && cellShifts.status === "unchecked") void session.requestCellShiftAvailability();
  }, [cellsOpen, cellShifts.canCheck, cellShifts.status, snapshot.workbook, snapshot.selection, snapshot.editing, session]);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = async (option: {enabled: boolean; command: WorkbookSessionCommand}) => {
    if (!option.enabled || pending.current) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const outcome = await session.execute(option.command);
      if (!mounted.current) return;
      onOutcome(outcome);
      if (outcome.status === "rejected") setError(outcome.message);
      else returnFocusToGrid();
    } catch (failure) {if (mounted.current) {setError(String(failure)); onError(failure);}}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>
    <div className="relative" onBlur={event => {if (!event.currentTarget.contains(event.relatedTarget as Node | null)) setCellsOpen(false);}}
      onKeyDown={event => {if (event.key === "Escape") {event.preventDefault(); setCellsOpen(false); cellsTrigger.current?.focus();}}}>
      <button ref={cellsTrigger} type="button" data-testid="workbook-structure-cells" aria-label={t("menu.cells")}
        aria-expanded={cellsOpen} disabled={busy || !cellShifts.canCheck}
        className="w-28 rounded border border-gray-200 p-1 text-left text-sm disabled:opacity-40"
        onClick={() => setCellsOpen(open => !open)}>{t("menu.cells")} ▾</button>
      {cellsOpen ? <div role="group" aria-label={t("menu.cells")} aria-busy={cellShifts.status !== "ready"}
        className="absolute left-0 top-full z-30 mt-1 w-80 rounded border border-gray-200 bg-white p-1 text-sm shadow-lg">
        {cellShifts.status !== "ready" ? <div role="status" className="px-2 py-1 text-gray-500">{t("cellShift.checking")}</div> : null}
        {cellShifts.options.map(option => <button type="button" key={`${option.operation}-${option.axis}`}
          data-testid={`workbook-cell-shift-${option.operation}-${option.axis}`} disabled={busy || !option.enabled}
          className="block w-full rounded px-2 py-1.5 text-left hover:bg-gray-100 disabled:opacity-45"
          onClick={() => {setCellsOpen(false); void run(option);}}>
          {t(option.operation === "insert" ? option.axis === "row" ? "cellShift.insertDown" : "cellShift.insertRight"
            : option.axis === "row" ? "cellShift.deleteUp" : "cellShift.deleteLeft")}
          {option.reason ? <span className="block text-xs text-gray-600">{option.reason.message}</span> : null}
        </button>)}
        {cellShifts.retryable ? <button type="button" className="m-1 rounded border px-2 py-1"
          onClick={() => void session.requestCellShiftAvailability()}>{t("cellShift.retry")}</button> : null}
      </div> : null}
    </div>
    {model.axes.map(axis => <select key={axis.axis} data-testid={`workbook-structure-${axis.axis}`}
      aria-label={t(axis.axis === "row" ? "menu.rows" : "menu.columns")} value="" disabled={busy || !axis.options.some(option => option.enabled)}
      className="w-28 rounded border border-gray-200 p-1 text-sm disabled:opacity-40" onChange={event => {
        const option = axis.options.find(option => option.operation === event.target.value); if (option) void run(option);
      }}>
      <option value="" disabled>{t(axis.axis === "row" ? "menu.rows" : "menu.columns")}</option>
      {axis.options.map(option => <option key={option.operation} value={option.operation} disabled={!option.enabled}>{t(labels[axis.axis][option.operation])}</option>)}
    </select>)}
    {getWorkbookOutlineReadModel(snapshot).axes.filter(axis => axis.groups.length).map(axis => <details key={`outline-${axis.axis}`} name="workbook-outline-controls" className="relative text-sm">
      <summary>{t(axis.axis === "row" ? "contextMenu.groupRows" : "contextMenu.groupColumns")}</summary>
      <div className="absolute z-30 max-h-72 min-w-48 overflow-auto rounded border bg-white p-2 shadow">
        <div className="flex gap-1">{axis.levels.map(level => <button key={level.level} type="button" disabled={busy || !level.enabled}
          aria-label={t(axis.axis === "row" ? "outline.showRowLevel" : "outline.showColumnLevel", {level: level.level})}
          className="rounded border px-2" onClick={() => void run(level)}>{level.level}</button>)}</div>
        {axis.groups.map(group => <button key={group.id} type="button" disabled={busy || !group.enabled}
          data-testid={`workbook-outline-${axis.axis}-${group.id}`} className="block whitespace-nowrap rounded p-1"
          onClick={() => void run(group)}>{t(axis.axis === "row" ? group.collapsed ? "outline.expandRows" : "outline.collapseRows"
            : group.collapsed ? "outline.expandColumns" : "outline.collapseColumns", {start: group.startLabel, end: group.endLabel})}</button>)}
      </div>
    </details>)}
    {error ? <span role="alert" className="text-sm text-red-700">{error}</span> : null}
  </>;
}
