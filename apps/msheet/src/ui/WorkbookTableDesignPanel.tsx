import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getWorkbookTablePanelReadModel, getWorkbookToolbarTableReadModel, resolveWorkbookTablePanelResize, type WorkbookSession} from "./spreadsheet-ui-session";
import {Button, IconButton} from "./kit/Button";
import {Checkbox} from "./kit/Checkbox";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {Select, TextInput} from "./kit/inputs";
import {PanelSection, PanelShell} from "./kit/PanelShell";
import {UiLanguageProvider, useUiStrings} from "./kit/ui-language";
import {useCommitField, useOwnedDraft} from "./kit/use-commit-field";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField} from "./controls/use-reference-pick-field";
import {DeleteIcon} from "./icons";
import type {UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type Model = NonNullable<ReturnType<typeof getWorkbookTablePanelReadModel>>;
type Command = Parameters<WorkbookSession["execute"]>[0];
type SortKey = {columnId: string; order: "asc" | "desc"};

const optionLabels: Record<string, UiMessageKey> = {headerRow: "toolbar.tableHeaderRow", totalRow: "toolbar.tableTotalRow", bandedRows: "toolbar.tableBandedRows",
  bandedColumns: "toolbar.tableBandedColumns", firstColumn: "toolbar.tableFirstColumn", lastColumn: "toolbar.tableLastColumn", filterButton: "toolbar.tableFilterButton"};
const columnLabels: Record<string, UiMessageKey> = {insertBefore: "contextMenu.insertColumnsLeft", insertAfter: "contextMenu.insertColumnsRight", delete: "contextMenu.deleteColumns"};
const rowLabels: Record<string, UiMessageKey> = {insertBefore: "contextMenu.insertRowsAbove", insertAfter: "contextMenu.insertRowsBelow", delete: "contextMenu.deleteRows"};

/**
 * The table design panel (docs/ui-shell.md, "Apply semantics", live): bound to the table it was opened on by its
 * durable id, whatever the selection does. Each option is one command; the name is a commit field; sorting and
 * resizing are one-shot drafts with their own button. Converting or deleting the table closes the panel (target lost).
 */
export function WorkbookTableDesignPanel({session, tableId, displayLanguage, onClose, onTargetLost = onClose, onCollapse = onClose, onOutcome, onError, returnFocusToGrid}: {
  session: WorkbookSession; tableId: string; displayLanguage?: DisplayLanguageSetting; onClose(): void;
  /** The table is gone (converted to a range, deleted, or removed by undo). Defaults to `onClose`. */
  onTargetLost?(): void;
  onCollapse?(): void;
  onOutcome(result: WorkbookInteractionResult): void;
  onError(error: unknown): void;
  returnFocusToGrid(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookTablePanelReadModel(snapshot, tableId);
  const lost = useRef(onTargetLost); lost.current = onTargetLost;
  useEffect(() => {if (!model) lost.current();}, [tableId, model === null]);
  if (!model) return null;
  // Row and column edits act on the selected rows or columns of this table only.
  const selected = getWorkbookToolbarTableReadModel(snapshot);
  const structure = selected.activeTable?.id === tableId ? selected : null;
  return <UiLanguageProvider displayLanguage={displayLanguage}>
    <TablePanelBody key={tableId} session={session} model={model} structure={structure} onClose={onClose} onCollapse={onCollapse}
      onOutcome={onOutcome} onError={onError} returnFocusToGrid={returnFocusToGrid} />
  </UiLanguageProvider>;
}

function TablePanelBody({session, model, structure, onClose, onCollapse, onOutcome, onError, returnFocusToGrid}: {
  session: WorkbookSession; model: Model; structure: ReturnType<typeof getWorkbookToolbarTableReadModel> | null;
  onClose(): void; onCollapse(): void; onOutcome(result: WorkbookInteractionResult): void; onError(error: unknown): void; returnFocusToGrid(): void;
}) {
  const {t} = useUiStrings(), title = t("tableDesign.title");
  const [busy, setBusy] = useState(false), [failure, setFailure] = useState<string>();
  const pending = useRef(false), mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  /** One command at a time; `focusGrid` returns focus to the grid first (structure edits, sort, convert). */
  const run = async (command: Command | null, focusGrid = false) => {
    if (!command || pending.current) return false;
    pending.current = true; setBusy(true); setFailure(undefined);
    if (focusGrid) returnFocusToGrid();
    try {
      const result = await session.execute(command);
      if (mounted.current) {onOutcome(result); if (result.status === "rejected") setFailure(result.message);}
      return result.status !== "rejected";
    } catch (error) {
      if (mounted.current) {setFailure(error instanceof Error ? error.message : String(error)); onError(error);}
      return false;
    } finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <PanelShell label={title} title={title} testId="workbook-table-design-panel" busy={busy}
    target={t("tableDesign.target", {name: model.name, sheet: model.sheetName, range: model.rangeText})} onClose={onClose} onCollapse={onCollapse}
    alerts={failure ? <InlineError className="px-3 py-2">{failure}</InlineError> : null}>
    <fieldset disabled={!model.enabled} className="flex min-h-0 flex-1 flex-col gap-4 overflow-y-auto p-3">
      <TableNameField session={session} model={model} />
      <fieldset disabled={busy} className="flex flex-col gap-4">
        <PanelSection title={t("toolbar.tableStyleOptions")}>
          <div className="grid grid-cols-2 gap-2">
            {model.styleOptions.map(option => <Checkbox key={option.id} checked={option.checked} disabled={!option.enabled}
              data-testid={`workbook-table-option-${option.id}`} label={t(optionLabels[option.id])} onChange={() => {void run(option.command);}} />)}
          </div>
        </PanelSection>
        <TableSortSection model={model} run={command => run(command, true)} />
        <TableResizeSection session={session} model={model} run={command => run(command, true)} />
        <PanelSection title={t("tableDesign.rowsAndColumns")}>
          <div className="grid grid-cols-2 gap-2">
            <div className="flex flex-col gap-1">{(structure?.rowEdits ?? []).map(option => <Button key={option.id} size="sm" className="justify-start"
              data-testid={`workbook-table-row-${option.id}`} disabled={!option.enabled} onClick={() => {void run(option.command, true);}}>{t(rowLabels[option.id])}</Button>)}</div>
            <div className="flex flex-col gap-1">{(structure?.columnEdits ?? []).map(option => <Button key={option.id} size="sm" className="justify-start"
              data-testid={`workbook-table-column-${option.id}`} disabled={!option.enabled} onClick={() => {void run(option.command, true);}}>{t(columnLabels[option.id])}</Button>)}</div>
          </div>
          {structure ? null : <p className="text-caption text-fg-muted">{t("tableDesign.selectInTable")}</p>}
        </PanelSection>
        <Button variant="danger-subtle" className="self-start" disabled={!model.convertToRangeCommand}
          onClick={() => {void run(model.convertToRangeCommand, true);}}>{t("toolbar.convertTableToRange")}</Button>
      </fieldset>
    </fieldset>
  </PanelShell>;
}

/** The table name: a live commit field (Enter or blur renames, Escape reverts; a rejected name stays with its error). */
function TableNameField({session, model}: {session: WorkbookSession; model: Model}) {
  const {t} = useUiStrings(), tableId = model.tableId;
  const field = useCommitField({value: model.name, format: name => name, parse: name => ({ok: true, value: name}),
    commit: async (name: string) => {
      const result = await session.execute({kind: "table.rename", tableId, name});
      if (result.status === "rejected") throw new Error(result.message);
      return result.status === "committed";
    },
    failureMessage: t("inspector.commitFailed")});
  return <Field label={t("toolbar.tableName")} error={field.error}><TextInput {...field.inputProps} data-testid="workbook-table-name" /></Field>;
}

/**
 * Resize (Excel's Resize Table): the new range, typed or picked on the table's own sheet, applied once with Resize (not
 * a panel draft). The draft follows the table's current range whenever that changes.
 */
function TableResizeSection({session, model, run}: {session: WorkbookSession; model: Model; run(command: Command): Promise<boolean>}) {
  const {t} = useUiStrings();
  // Owned by the table's range: a resize (or its undo) drops the draft, so the field shows the new range.
  const [range, setRange] = useOwnedDraft(model.rangeText, model.rangeText);
  const [error, setError] = useState<string>();
  const pick = useReferencePickField({picker: session, targetId: `tableResize:${model.tableId}`, mode: "range", allowMultiple: false,
    sheetPolicy: "owner", ownerSheetId: model.sheetId, onCommit: result => {setRange(result.value); setError(undefined);}});
  const submit = () => {
    if (pick.picking) return;
    const resolved = resolveWorkbookTablePanelResize(session.snapshot(), model.tableId, range);
    if (!resolved.ok) {
      setError(resolved.code === "wholeAxisUnsupported" ? t("referenceField.wholeAxisUnsupported") : resolved.code === "movedStart" ? t("tableDesign.resizeKeepStart", {cell: resolved.start}) : t("tableDesign.resizeInvalidRange"));
      return;
    }
    void run(resolved.command);
  };
  return <PanelSection title={t("tableDesign.resizeTitle")}>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); submit();}}>
      <ReferenceField pick={pick} label={t("tableDesign.resizeRange")} inputTestId="workbook-table-resize-range" size="sm" value={range}
        readOnly={pick.picking} errorMessage={error} invalid={Boolean(error)} pickLabel={t("referenceField.pick")} doneLabel={t("referenceField.done")}
        onValueChange={value => {setRange(value); setError(undefined);}} />
      <Button size="sm" variant="primary" type="submit" className="self-start">{t("tableDesign.applyResize")}</Button>
    </form>
  </PanelSection>;
}

/** Multi-level sort: a draft of keys applied once with Apply (not a panel draft: it never commits on a switch). */
function TableSortSection({model, run}: {model: Model; run(command: Command): Promise<boolean>}) {
  const {t} = useUiStrings(), columns = model.columns;
  const [keys, setKeys] = useState<SortKey[]>(() => [{columnId: columns[0]?.id ?? "", order: "asc"}]);
  const update = (index: number, patch: Partial<SortKey>) => setKeys(current => current.map((key, i) => i === index ? {...key, ...patch} : key));
  return <PanelSection title={t("toolbar.sortTable.title")}>
    <form className="flex flex-col gap-2" onSubmit={event => {event.preventDefault(); void run({kind: "session.sortTableColumns", tableId: model.tableId, keys});}}>
      {keys.map((key, index) => <div key={index} className="flex items-center gap-1">
        <Select className="flex-1" aria-label={`${t(index ? "toolbar.sortTable.thenBy" : "toolbar.sortTable.sortBy")} ${index + 1}`} value={key.columnId}
          onChange={event => update(index, {columnId: event.target.value})}>
          {!columns.some(column => column.id === key.columnId) ? <option value={key.columnId} disabled>{t("toolbar.sortTable.sortBy")}</option> : null}
          {columns.map(column => <option key={column.id} value={column.id} disabled={keys.some((other, i) => i !== index && other.columnId === column.id)}>{column.name}</option>)}
        </Select>
        <Select className="w-24" aria-label={`${t("toolbar.sortTable.order")} ${index + 1}`} value={key.order}
          onChange={event => {const order = event.target.value; if (order === "asc" || order === "desc") update(index, {order});}}>
          <option value="asc">{t("toolbar.sortTable.ascending")}</option><option value="desc">{t("toolbar.sortTable.descending")}</option>
        </Select>
        <IconButton size="sm" label={`${t("toolbar.sortTable.deleteLevel")} ${index + 1}`} disabled={keys.length === 1}
          onClick={() => setKeys(current => current.filter((_, i) => i !== index))}><DeleteIcon /></IconButton>
      </div>)}
      <div className="flex gap-2">
        <Button size="sm" disabled={keys.length >= columns.length}
          onClick={() => {const column = columns.find(column => !keys.some(key => key.columnId === column.id)); if (column) setKeys(current => [...current, {columnId: column.id, order: "asc"}]);}}>
          {t("toolbar.sortTable.addLevel")}</Button>
        <Button size="sm" variant="primary" type="submit">{t("tableDesign.applySort")}</Button>
      </div>
    </form>
  </PanelSection>;
}
