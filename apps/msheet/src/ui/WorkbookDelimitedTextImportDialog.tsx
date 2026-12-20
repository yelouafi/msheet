import {useMemo, useRef, useState} from "react";
import {getWorkbookDelimitedTextImportPreview, type DelimitedTextDelimiter, type WorkbookRowImportOptions} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Select} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";

const DELIMITERS = [[",", "textToColumns.delimiter.comma"], [";", "textToColumns.delimiter.semicolon"], ["\t", "textToColumns.delimiter.tab"],
  ["|", "textToColumns.delimiter.pipe"]] as const;

/** CSV/TSV import options over a raw preview of `rows`, the file split by `delimiter` (sniffed; the select re-splits it).
 * It says that the file becomes a new sheet (`sheetName`) of this workbook, since File > Open also leads here.
 * It cannot close while the import runs; Import has the initial focus; Cancel and Escape return focus to the grid. */
export function WorkbookDelimitedTextImportDialog({name, sheetName, rows, delimiter, onDelimiterChange, busy, error, onImport, onCancel, displayLanguage}: {
  name: string; sheetName: string; rows: readonly (readonly string[])[]; delimiter: DelimitedTextDelimiter; onDelimiterChange(delimiter: DelimitedTextDelimiter): void;
  busy: boolean; error: string | null;
  onImport(options: WorkbookRowImportOptions): void; onCancel(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage);
  const dialog = useRef<ModalDialogHandle>(null), importButton = useRef<HTMLButtonElement>(null);
  const [offset, setOffset] = useState(0), [importFormulas, setImportFormulas] = useState(false);
  const preview = useMemo(() => getWorkbookDelimitedTextImportPreview(rows, offset), [rows, offset]);
  // Column types belong to one split: a new delimiter (new rows) resets them and the column page.
  const [typed, setTyped] = useState<{rows: typeof rows; types: ("automatic" | "text")[]}>(() => ({rows, types: Array(preview.columnCount).fill("automatic")}));
  if (typed.rows !== rows) {setTyped({rows, types: Array(preview.columnCount).fill("automatic")}); setOffset(0);}
  const columnTypes = typed.types, setColumnTypes = (update: (previous: ("automatic" | "text")[]) => ("automatic" | "text")[]) =>
    setTyped(current => ({...current, types: update(current.types)}));
  return <ModalDialog ref={dialog} testId="delimited-import-dialog" size="xl" fillHeight busy={busy} title={t("delimitedImport.title")}
    initialFocusRef={importButton} canClose={() => !busy} onClose={onCancel}
    onReturnFocus={() => document.querySelector<HTMLElement>('[data-testid="workbook-grid"]')?.focus()}
    footer={<>
      <Button disabled={busy} onClick={() => dialog.current?.close()}>{t("delimitedImport.cancel")}</Button>
      <Button ref={importButton} variant="primary" disabled={busy} data-testid="delimited-import-apply"
        onClick={() => onImport({columnTypes, importFormulas})}>{t(busy ? "delimitedImport.importing" : "delimitedImport.import")}</Button>
    </>}>
    {/* A grid row gives the fieldset a definite height, so the raw preview scrolls inside it. */}
    <div className="grid min-h-0 min-w-0 flex-1 grid-rows-[auto_auto_auto_minmax(0,1fr)_auto]">
    <p className="truncate text-control text-fg-secondary" title={name}>{name}</p>
    <p className="mt-3 text-control" data-testid="delimited-import-destination">{t("delimitedImport.addsSheet", {name: sheetName})}</p>
    <p className="my-3 text-control text-fg-secondary">{t("delimitedImport.explanation")}</p>
    <fieldset disabled={busy} className="min-h-0 min-w-0">
      <div className="flex h-full min-h-0 min-w-0 flex-col gap-3">
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-x-4 gap-y-2">
          <span className="text-control">{t("delimitedImport.preview", {rows: preview.rowCount, columns: preview.columnCount})}</span>
          <label className="flex items-center gap-2 text-control">{t("textToColumns.delimiter")}
            <Select data-testid="delimited-import-delimiter" value={delimiter}
              onChange={event => onDelimiterChange(DELIMITERS.find(([value]) => value === event.target.value)?.[0] ?? ",")}>
              {DELIMITERS.map(([value, label]) => <option key={value} value={value}>{t(label)}</option>)}
            </Select>
          </label>
        </div>
        {preview.columnCount ? <div tabIndex={0} role="region" aria-label={t("delimitedImport.rawPreview")}
          className="min-h-0 min-w-0 flex-1 overflow-auto rounded-control border border-border">
          <table className="w-full border-collapse text-body" aria-label={t("delimitedImport.rawPreview")}>
            <thead className="sticky top-0 bg-surface-muted"><tr>{preview.columns.map(col => <th key={col} className="min-w-40 border-b border-border p-2 text-left font-medium">
              <label className="flex flex-col gap-1">{t("delimitedImport.column", {number: col + 1})}
                <Select data-testid={`delimited-import-column-${col}`} className="font-normal"
                  value={columnTypes[col]} onChange={event => {
                    const type = event.target.value === "text" ? "text" : "automatic";
                    setColumnTypes(previous => previous.map((value, index) => index === col ? type : value));
                  }}>
                  <option value="automatic">{t("delimitedImport.automatic")}</option>
                  <option value="text">{t("delimitedImport.text")}</option>
                </Select>
              </label>
            </th>)}</tr></thead>
            <tbody>{preview.rows.map((row, index) => <tr key={index}>{row.map((field, col) =>
              <td key={col} className="max-w-64 whitespace-pre-wrap break-words border-b border-border p-2 align-top">{field}</td>)}</tr>)}</tbody>
          </table>
        </div> : <p className="text-control text-fg-secondary">{t("delimitedImport.empty")}</p>}
        {preview.columnCount > preview.pageSize ? <div className="flex shrink-0 items-center gap-3 text-control">
          <Button size="sm" data-testid="delimited-import-previous" disabled={preview.start === 0}
            onClick={() => setOffset(preview.start - preview.pageSize)}>{t("delimitedImport.previous")}</Button>
          <span>{t("delimitedImport.columns", {start: preview.start + 1, end: preview.end, total: preview.columnCount})}</span>
          <Button size="sm" data-testid="delimited-import-next" disabled={preview.end === preview.columnCount}
            onClick={() => setOffset(preview.end)}>{t("delimitedImport.next")}</Button>
        </div> : null}
        {/* Column typing choices for the whole file. */}
        <div className="flex shrink-0 flex-wrap items-center justify-between gap-2">
          <Checkbox data-testid="delimited-import-formulas" label={t("delimitedImport.formulas")}
            checked={importFormulas} onChange={event => setImportFormulas(event.target.checked)} />
          <Button size="sm" data-testid="delimited-import-all-text" disabled={!preview.columnCount}
            onClick={() => setColumnTypes(() => Array(preview.columnCount).fill("text"))}>{t("delimitedImport.allText")}</Button>
        </div>
      </div>
    </fieldset>
    {error ? <InlineError className="mt-3 text-control">{error}</InlineError> : null}
    </div>
  </ModalDialog>;
}
