import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarTableReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Props = {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void};
const columnLabels: Record<string, UiMessageKey> = {insertBefore: "contextMenu.insertColumnsLeft", insertAfter: "contextMenu.insertColumnsRight", delete: "contextMenu.deleteColumns"};
const rowLabels: Record<string, UiMessageKey> = {insertBefore: "contextMenu.insertRowsAbove", insertAfter: "contextMenu.insertRowsBelow", delete: "contextMenu.deleteRows"};
const labels: Record<string, UiMessageKey> = {headerRow: "toolbar.tableHeaderRow", totalRow: "toolbar.tableTotalRow", bandedRows: "toolbar.tableBandedRows", bandedColumns: "toolbar.tableBandedColumns", firstColumn: "toolbar.tableFirstColumn", lastColumn: "toolbar.tableLastColumn", filterButton: "toolbar.tableFilterButton"};
export function WorkbookTableControls(props: Props) {
  const snapshot = useSyncExternalStore(props.session.subscribe, props.session.snapshot), model = getWorkbookToolbarTableReadModel(snapshot);
  return model.activeTable ? <TableControls key={model.activeTable.id} {...props} model={model} /> : null;
}
function TableControls({session, model, displayLanguage, onOutcome, onError, returnFocusToGrid}: Props & {model: ReturnType<typeof getWorkbookToolbarTableReadModel>}) {
  const {t} = getUiStrings(displayLanguage), table = model.activeTable!;
  const [name, setName] = useState(table.name), [error, setError] = useState<string>(), [busy, setBusy] = useState(false), [left, setLeft] = useState(0);
  const [maxHeight, setMaxHeight] = useState<number>();
  const [sortKeys, setSortKeys] = useState<{columnId: string; order: "asc" | "desc"}[]>([{columnId: table.columns[0].id, order: "asc"}]);
  const pending = useRef(false), mounted = useRef(true), root = useRef<HTMLDetailsElement>(null);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  useEffect(() => {setName(table.name); setError(undefined);}, [table.name]);
  const measure = () => {
    if (!root.current?.open) return;
    const rect = root.current.getBoundingClientRect(), width = Math.min(320, window.innerWidth * .85);
    setLeft(Math.max(-rect.left, Math.min(0, window.innerWidth - rect.left - width - 8)));
    setMaxHeight(Math.max(120, window.innerHeight - rect.bottom - 16));
  };
  useEffect(() => {window.addEventListener("resize", measure); return () => window.removeEventListener("resize", measure);}, []);
  const run = async (command: Parameters<WorkbookSession["execute"]>[0], restoreFocus = false) => {
    if (pending.current || !model.enabled) return;
    pending.current = true; setBusy(true); setError(undefined);
    if (restoreFocus) returnFocusToGrid();
    try {
      const result = await session.execute(command);
      if (mounted.current) {onOutcome(result); if (result.status === "rejected") setError(result.message);}
    } catch (error) {if (mounted.current) {setError(String(error)); onError(error);}}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <details ref={root} data-testid="workbook-table-controls" className="relative" onToggle={measure} onKeyDown={event => {
    if (event.key === "Escape") {event.preventDefault(); if (root.current) {root.current.open = false; root.current.querySelector("summary")?.focus();}}
  }}>
    <summary className="cursor-pointer rounded px-2 py-1 text-sm text-green-800 hover:bg-green-50">{table.name}</summary>
    <div data-testid="workbook-table-controls-panel" style={{left, maxHeight}} className="absolute top-full z-50 mt-1 w-80 max-w-[85vw] overflow-y-auto rounded border border-gray-200 bg-white p-3 shadow-lg">
      <form className="mb-3 flex items-end gap-2" onSubmit={event => {event.preventDefault(); void run({kind: "table.rename", tableId: table.id, name});}}>
        <label className="min-w-0 flex-1 text-sm">{t("toolbar.tableName")}<input className="mt-1 w-full rounded border border-gray-300 p-1" value={name} disabled={busy || !model.enabled}
          onChange={event => {setName(event.target.value); setError(undefined);}} /></label>
        <button type="submit" className="rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" disabled={busy || !model.enabled}>{t("sheet.tabColorApply")}</button>
      </form>
      <div className="grid grid-cols-2 gap-2" aria-label={t("toolbar.tableStyleOptions")}>
        {model.styleOptions?.options.map(option => <label key={option.id} className="flex items-center gap-2 text-sm"><input type="checkbox" checked={option.checked} disabled={busy || !option.enabled}
          onChange={() => {void run(option.command);}} />{t(labels[option.id])}</label>)}
      </div>
      <form className="mt-3 border-t border-gray-200 pt-3" onSubmit={event => {event.preventDefault(); void run({kind: "session.sortTableColumns", tableId: table.id, keys: sortKeys});}}>
        <div className="max-h-40 space-y-2 overflow-y-auto">
          {sortKeys.map((key, index) => <div key={index} className="flex items-center gap-1">
            <select className="min-w-0 flex-1 rounded border border-gray-300 p-1 text-sm" aria-label={`${t(index ? "toolbar.sortTable.thenBy" : "toolbar.sortTable.sortBy")} ${index + 1}`} value={key.columnId} disabled={busy || !model.enabled}
              onChange={event => setSortKeys(keys => keys.map((key, i) => i === index ? {...key, columnId: event.target.value} : key))}>
              {!table.columns.some(column => column.id === key.columnId) ? <option value={key.columnId} disabled>{t("toolbar.sortTable.sortBy")}</option> : null}
              {table.columns.map(column => <option key={column.id} value={column.id} disabled={sortKeys.some((key, i) => i !== index && key.columnId === column.id)}>{column.name}</option>)}
            </select>
            <select className="w-24 rounded border border-gray-300 p-1 text-sm" aria-label={`${t("toolbar.sortTable.order")} ${index + 1}`} value={key.order} disabled={busy || !model.enabled}
              onChange={event => {const order = event.target.value; if (order === "asc" || order === "desc") setSortKeys(keys => keys.map((key, i) => i === index ? {...key, order} : key));}}>
              <option value="asc">{t("toolbar.sortTable.ascending")}</option><option value="desc">{t("toolbar.sortTable.descending")}</option>
            </select>
            <button type="button" aria-label={`${t("toolbar.sortTable.deleteLevel")} ${index + 1}`} className="px-1 disabled:opacity-40" disabled={busy || !model.enabled || sortKeys.length === 1}
              onClick={() => setSortKeys(keys => keys.filter((_, i) => i !== index))}>×</button>
          </div>)}
        </div>
        <div className="mt-2 flex gap-2">
          <button type="button" className="rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" disabled={busy || !model.enabled || sortKeys.length >= table.columns.length}
            onClick={() => {const column = table.columns.find(column => !sortKeys.some(key => key.columnId === column.id)); if (column) setSortKeys(keys => [...keys, {columnId: column.id, order: "asc"}]);}}>{t("toolbar.sortTable.addLevel")}</button>
          <button type="submit" className="rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" disabled={busy || !model.enabled}>{t("toolbar.sortTable.title")}</button>
        </div>
      </form>
      <div className="mt-3 flex flex-col gap-1">{model.columnEdits.map(option => <button key={option.id} type="button"
        data-testid={`workbook-table-column-${option.id}`} className="rounded border border-gray-200 px-2 py-1 text-left text-sm disabled:opacity-40"
        disabled={busy || !option.enabled} onClick={() => void run(option.command, true)}>{t(columnLabels[option.id])}</button>)}</div>
      <div className="mt-3 flex flex-col gap-1">{model.rowEdits.map(option => <button key={option.id} type="button"
        data-testid={`workbook-table-row-${option.id}`} className="rounded border border-gray-200 px-2 py-1 text-left text-sm disabled:opacity-40"
        disabled={busy || !option.enabled} onClick={() => void run(option.command, true)}>{t(rowLabels[option.id])}</button>)}</div>
      {error ? <p role="alert" className="my-2 text-sm text-red-700">{error}</p> : null}
      <button type="button" className="mt-3 w-full rounded border border-gray-200 px-2 py-1 text-sm disabled:opacity-40" disabled={busy || !model.enabled}
        onClick={() => {if (model.convertToRangeCommand) void run(model.convertToRangeCommand, true);}}>{t("toolbar.convertTableToRange")}</button>
    </div>
  </details>;
}
