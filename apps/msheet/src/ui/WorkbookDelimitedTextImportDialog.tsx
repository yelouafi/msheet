import {useEffect, useMemo, useRef, useState} from "react";
import {getWorkbookDelimitedTextImportPreview, type WorkbookRowImportOptions} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";

export function WorkbookDelimitedTextImportDialog({name, rows, busy, error, onImport, onCancel, displayLanguage}: {
  name: string; rows: readonly (readonly string[])[]; busy: boolean; error: string | null;
  onImport(options: WorkbookRowImportOptions): void; onCancel(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const root = useRef<HTMLDivElement>(null), cancel = useRef<HTMLButtonElement>(null);
  const [offset, setOffset] = useState(0), [importFormulas, setImportFormulas] = useState(false);
  const preview = useMemo(() => getWorkbookDelimitedTextImportPreview(rows, offset), [rows, offset]);
  const [columnTypes, setColumnTypes] = useState<("automatic" | "text")[]>(() => Array(preview.columnCount).fill("automatic"));
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: cancel,
    onClose: () => {if (!busy) onCancel();},
    onReturnFocus: () => {
      if (busy) root.current?.focus();
      else document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus();
    }});
  useEffect(() => {if (busy) root.current?.focus();}, [busy]);
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <div ref={root} tabIndex={-1} role="dialog" aria-modal="true" aria-label={t("delimitedImport.title")} data-testid="delimited-import-dialog"
      aria-busy={busy} className="grid max-h-[90vh] min-w-0 w-full max-w-5xl grid-rows-[auto_auto_auto_minmax(0,1fr)_auto] overflow-hidden rounded-xl border border-gray-200 bg-white p-5 shadow-xl">
      <h2 className="shrink-0 text-lg font-semibold">{t("delimitedImport.title")}</h2>
      <p className="shrink-0 truncate text-sm text-gray-600" title={name}>{name}</p>
      <p className="my-3 shrink-0 text-sm text-gray-600">{t("delimitedImport.explanation")}</p>
      <fieldset disabled={busy} className="min-h-0 min-w-0 flex-1">
        <div className="flex h-full min-h-0 min-w-0 flex-col gap-3">
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-2">
          <span className="text-sm">{t("delimitedImport.preview", {rows: preview.rowCount, columns: preview.columnCount})}</span>
          <button type="button" data-testid="delimited-import-all-text" disabled={!preview.columnCount}
            className="rounded border border-gray-300 px-3 py-1.5 text-sm disabled:opacity-40"
            onClick={() => setColumnTypes(Array(preview.columnCount).fill("text"))}>{t("delimitedImport.allText")}</button>
        </div>
        {preview.columnCount ? <div tabIndex={0} role="region" aria-label={t("delimitedImport.rawPreview")}
          className="min-h-0 min-w-0 flex-1 overflow-auto rounded border border-gray-200">
          <table className="w-full border-collapse text-sm" aria-label={t("delimitedImport.rawPreview")}>
            <thead className="sticky top-0 bg-gray-50"><tr>{preview.columns.map(col => <th key={col} className="min-w-40 border-b p-2 text-left font-medium">
              <label className="flex flex-col gap-1">{t("delimitedImport.column", {number: col + 1})}
                <select data-testid={`delimited-import-column-${col}`} className="rounded border border-gray-300 bg-white p-1 font-normal"
                  value={columnTypes[col]} onChange={event => {
                    const type = event.target.value === "text" ? "text" : "automatic";
                    setColumnTypes(previous => previous.map((value, index) => index === col ? type : value));
                  }}>
                  <option value="automatic">{t("delimitedImport.automatic")}</option>
                  <option value="text">{t("delimitedImport.text")}</option>
                </select>
              </label>
            </th>)}</tr></thead>
            <tbody>{preview.rows.map((row, index) => <tr key={index}>{row.map((field, col) =>
              <td key={col} className="max-w-64 whitespace-pre-wrap break-words border-b border-gray-100 p-2 align-top">{field}</td>)}</tr>)}</tbody>
          </table>
        </div> : <p className="text-sm text-gray-600">{t("delimitedImport.empty")}</p>}
        {preview.columnCount > preview.pageSize ? <div className="flex shrink-0 items-center gap-3 text-sm">
          <button type="button" data-testid="delimited-import-previous" disabled={preview.start === 0} className="rounded border px-2 py-1 disabled:opacity-40"
            onClick={() => setOffset(preview.start - preview.pageSize)}>{t("delimitedImport.previous")}</button>
          <span>{t("delimitedImport.columns", {start: preview.start + 1, end: preview.end, total: preview.columnCount})}</span>
          <button type="button" data-testid="delimited-import-next" disabled={preview.end === preview.columnCount} className="rounded border px-2 py-1 disabled:opacity-40"
            onClick={() => setOffset(preview.end)}>{t("delimitedImport.next")}</button>
        </div> : null}
        <label className="flex shrink-0 items-center gap-2 text-sm"><input type="checkbox" data-testid="delimited-import-formulas"
          checked={importFormulas} onChange={event => setImportFormulas(event.target.checked)} />{t("delimitedImport.formulas")}</label>
        </div>
      </fieldset>
      {error ? <p role="alert" className="mt-3 shrink-0 text-sm text-red-700">{error}</p> : null}
      <div className="mt-4 flex shrink-0 justify-end gap-2">
        <button ref={cancel} type="button" disabled={busy} className="rounded px-3 py-2 text-sm disabled:opacity-40"
          onClick={closeAndRestoreFocus}>{t("delimitedImport.cancel")}</button>
        <button type="button" disabled={busy} data-testid="delimited-import-apply" className="rounded bg-green-700 px-4 py-2 text-sm text-white disabled:opacity-40"
          onClick={() => onImport({columnTypes, importFormulas})}>{t(busy ? "delimitedImport.importing" : "delimitedImport.import")}</button>
      </div>
    </div>
  </div>;
}
