import {useCallback, useEffect, useId, useRef, useState, type KeyboardEvent} from "react";
import type {NamedRangeCommand, NamedRangeErrorCode, NamedRangeItemReadModel, NamedRangeListFilter, NamedRangeListSort,
  getWorkbookNamedRangeManagerReadModel} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {SortDescendingIcon} from "./icons";
import {ReferenceField} from "./controls/ReferenceField";
import {useReferencePickField, type ReferencePicker} from "./controls/use-reference-pick-field";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {UiLanguageProvider} from "./kit/ui-language";
import {PanelShell} from "./kit/PanelShell";
import {Button, IconButton} from "./kit/Button";
import {Field} from "./kit/Field";
import {InlineError} from "./kit/InlineError";
import {ListBox} from "./kit/ListBox";
import {Select, TextInput} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";
import {useCommitFieldRegistration, useCommitFieldScope} from "./kit/use-commit-field";

type CommandResult = {readonly ok: true; readonly id?: string} | {readonly ok: false; readonly code: string};
export interface NamedRangeListViewState {filter: NamedRangeListFilter; sort: NamedRangeListSort; descending: boolean}
export interface NamedRangePanelViewProps {
  displayLanguage?: DisplayLanguageSetting;
  viewModel: ReturnType<typeof getWorkbookNamedRangeManagerReadModel>;
  listView: NamedRangeListViewState;
  onListViewChange(view: NamedRangeListViewState): void;
  /** "Refers to" of the first new name when there is no name to edit: the selection when the command ran. */
  initialReference: string;
  /** The session's reference pick: "Refers to" picks from the grid on any sheet. */
  picker: ReferencePicker;
  actions: {
    /** `expectedRevision`: the revision the draft was edited on. */
    dispatchCommand(command: NamedRangeCommand, expectedRevision: number): Promise<CommandResult>;
    currentRevision(): number;
  };
  /** Close (X): waits while the draft is dirty, like any panel switch. */
  onClose(): void;
  /** Cancel: discards the draft and closes. */
  onCancel(): void;
  onCollapse(): void;
  /** A one-line notice for the workspace message area. */
  onNotice(text: string): void;
  returnFocusToGrid(): void;
}

type Scope = "workbook" | `worksheet:${string}`;
interface Fields {name: string; scope: Scope; reference: string; comment: string}
/** The name being edited (`id`) or a new name with its default "Refers to". */
type Target = {id: string} | {reference: string};
interface ListSelection {ids: readonly string[]; active: string}
const FIELDS = ["name", "scope", "reference", "comment"] as const;
const FILTERS: readonly NamedRangeListFilter[] = ["all", "errors", "noErrors", "worksheet", "workbook", "defined", "tables"];
const SORTS: readonly [NamedRangeListSort, UiMessageKey][] = [["name", "namedRanges.name"], ["value", "namedRanges.value"],
  ["scope", "namedRanges.scope"], ["reference", "namedRanges.reference"], ["comment", "namedRanges.comment"]];
const ERROR_KEYS: Record<NamedRangeErrorCode | "nameCaptureConflict", UiMessageKey> = {
  commentTooLong: "namedRanges.error.commentTooLong", duplicateName: "namedRanges.error.duplicateName",
  emptyName: "namedRanges.error.emptyName", emptyReference: "namedRanges.error.emptyReference",
  generatedRange: "namedRanges.error.generatedRange", invalidName: "namedRanges.error.invalidName",
  invalidReference: "namedRanges.error.invalidReference", notFound: "namedRanges.error.notFound",
  scopeChangeNotAllowed: "namedRanges.error.scopeChangeNotAllowed", tableNameConflict: "namedRanges.error.tableNameConflict",
  unknownSheet: "namedRanges.error.unknownSheet", nameCaptureConflict: "namedRanges.error.nameCaptureConflict",
};
const NAME_ERRORS = new Set(["emptyName", "invalidName", "duplicateName", "tableNameConflict", "nameCaptureConflict"]);
const REFERENCE_ERRORS = new Set(["emptyReference", "invalidReference", "unknownSheet"]);

const fieldsOf = (item: NamedRangeItemReadModel): Fields => ({name: item.name, reference: item.reference, comment: item.comment,
  scope: item.scope.kind === "worksheet" ? `worksheet:${item.scope.sheetId}` : "workbook"});

/**
 * The named-range manager panel (docs/named-range-manager.md, Draft + Save): the session's list of names, then an
 * editor for one name or a new one. The draft holds only the fields the user changed; the others always show the
 * published definition. Save sends the revision the draft was edited on; while the draft is dirty, choosing another
 * name, New or a rail switch waits (Save, or Revert to discard). A stale save keeps the draft and posts a notice.
 */
export function NamedRangePanelView({displayLanguage, viewModel, listView, onListViewChange, initialReference, picker, actions,
  onClose, onCancel, onCollapse, onNotice, returnFocusToGrid}: NamedRangePanelViewProps) {
  const {t, language} = getUiStrings(displayLanguage);
  const submission = useSessionSubmit<string>({toError: () => "operationFailed"});
  const [error, setErrorState] = useState<string | null>(null);
  const shownError = error ?? submission.error ?? null;
  const setError = useCallback((code: string | null) => {setErrorState(code); submission.setError(undefined);}, [submission]);
  const [target, setTarget] = useState<Target>(() => viewModel.visibleItems[0] ? {id: viewModel.visibleItems[0].id} : {reference: initialReference});
  const [patch, setPatch] = useState<Partial<Fields>>({});
  const found = "id" in target ? viewModel.items.find(item => item.id === target.id) : undefined;
  // A name removed under a dirty draft (undo, a deleted sheet) keeps its last definition until the draft is resolved.
  const last = useRef<NamedRangeItemReadModel>(undefined);
  if (found) last.current = found;
  const selected = "id" in target ? found ?? last.current : undefined;
  const base: Fields = selected ? fieldsOf(selected) : {name: "", scope: "workbook", reference: "reference" in target ? target.reference : "", comment: ""};
  const value: Fields = {...base, ...patch};
  const dirty = FIELDS.some(field => patch[field] !== undefined && patch[field] !== base[field]);
  const editable = selected ? selected.editable : true, definitionEditable = selected ? selected.definitionEditable : true;
  const canSave = dirty && editable && viewModel.enabled;
  // The revision the draft was edited on: set when it turns dirty, moved forward only by a rejected save, after the
  // re-resolved definition has been shown.
  const baseRevision = useRef<number | null>(null);
  if (!dirty) baseRevision.current = null;
  else if (baseRevision.current === null) baseRevision.current = viewModel.revision;

  // A field set back to its published value leaves the draft, so it follows publications (structural edits) again.
  const update = (next: Partial<Fields>) => {
    setPatch(current => {
      const merged: Partial<Fields> = {...current, ...next};
      for (const field of FIELDS) if (merged[field] === base[field]) delete merged[field];
      return merged;
    });
    setError(null);
  };
  const revert = useCallback(() => {setPatch({}); setError(null);}, [setError]);
  const formRef = useRef<HTMLFormElement>(null), listRef = useRef<HTMLDivElement>(null), nameRef = useRef<HTMLInputElement>(null);
  const scope = useCommitFieldScope();
  // Only Save commits the draft: a pending switch stays blocked until it is saved or reverted.
  useCommitFieldRegistration({element: () => formRef.current, isDirty: () => dirty, commit: () => Promise.resolve(!dirty), revert}, dirty);

  const focusTarget = useCallback((next: Target) => requestAnimationFrame(() => {
    if ("reference" in next) nameRef.current?.focus();
    else listRef.current?.querySelector<HTMLElement>('[role="option"][tabindex="0"]')?.focus();
  }), []);
  // The list's multi-selection and focused option when they are more than the shown name; more than one selected name
  // shows the batch delete instead of the editor.
  const [list, setList] = useState<ListSelection | null>(null);
  const show = useCallback((next: Target, selection: ListSelection | null = null) => {
    setTarget(next); setList(selection); setPatch({}); setError(null);
  }, [setError]);
  // Choosing other names or New over a dirty draft waits, like a rail switch, until the draft is saved or reverted.
  const [pending, setPending] = useState<{target: Target; list: ListSelection | null} | null>(null);
  const choose = (next: Target, selection: ListSelection | null = null) => {
    if (!dirty) {show(next, selection); focusTarget(next); return;}
    setPending({target: next, list: selection}); scope?.setBlocked(true);
  };
  // It is shown once the draft is clean and no save is running: after the save shows the saved name, and with the form
  // enabled again so focus lands.
  useEffect(() => {if (!dirty && pending && !submission.busy) {show(pending.target, pending.list); focusTarget(pending.target); setPending(null);}},
    [dirty, pending, submission.busy, show, focusTarget]);
  // A clean editor whose name is gone shows the first name, or a new one.
  useEffect(() => {
    if (dirty || !("id" in target) || found) return;
    show(viewModel.visibleItems[0] ? {id: viewModel.visibleItems[0].id} : {reference: viewModel.selectionReference});
  }, [dirty, target, found, viewModel, show]);
  // Opening the panel moves focus into it on the next frame (a close before then cancels it).
  useEffect(() => {
    const frame = focusTarget(target);
    return () => cancelAnimationFrame(frame);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const pickId = useId();
  const referencePick = useReferencePickField({picker, targetId: `${pickId}:reference`, mode: "range", allowMultiple: false,
    sheetPolicy: "any", ownerSheetId: viewModel.activeSheetId, style: "absolute", onCommit: result => update({reference: result.value})});
  const busy = submission.busy;

  const save = async () => {
    if (!canSave || referencePick.picking || submission.isBusy()) return;
    const sheetScope = value.scope === "workbook" ? {kind: "workbook" as const} : {kind: "worksheet" as const, sheetId: value.scope.slice(10)};
    const command: NamedRangeCommand = selected?.kind === "tableName" ? {kind: "renameTableName", id: selected.id, name: value.name}
      : "id" in target ? {kind: "updateNamedRange", id: target.id, name: value.name, reference: value.reference, scope: sheetScope, comment: value.comment}
      : {kind: "createNamedRange", name: value.name, reference: value.reference, scope: sheetScope, comment: value.comment};
    const result = await submission.run(() => actions.dispatchCommand(command, baseRevision.current ?? viewModel.revision));
    if (!result) return;
    if (!result.ok && result.code === "staleRevision") {
      // The definition shown now is the re-resolved one; the next Save is checked against what the user sees.
      baseRevision.current = actions.currentRevision();
      onNotice(t("namedRanges.staleRevision"));
      return;
    }
    if (!result.ok) {setError(result.code); return;}
    const next = result.id ? {id: result.id} : target;
    show(next); focusTarget(next);
  };
  const remove = async () => {
    if (!selected?.removable || dirty) return;
    const result = await submission.run(() => actions.dispatchCommand({kind: "deleteNamedRange", id: selected.id}, viewModel.revision));
    if (!result) return;
    if (!result.ok) {setError(result.code); return;}
    const index = viewModel.visibleItems.findIndex(item => item.id === selected.id);
    const rest = viewModel.visibleItems.filter(item => item.id !== selected.id), after = rest[Math.min(Math.max(index, 0), rest.length - 1)];
    const next = after ? {id: after.id} : {reference: viewModel.selectionReference};
    show(next); focusTarget(next);
  };
  const shownIds = list ? list.ids : "id" in target ? [target.id] : [];
  const batch = viewModel.visibleItems.filter(item => shownIds.includes(item.id));
  const multiple = batch.length > 1, removableIds = batch.filter(item => item.removable).map(item => item.id);
  // One command and one history entry; names the session would reject (tables, generated names) are left selected.
  const removeBatch = async () => {
    if (!removableIds.length || dirty) return;
    const result = await submission.run(() => actions.dispatchCommand({kind: "deleteNamedRanges", ids: [...removableIds]}, viewModel.revision));
    if (!result) return;
    if (!result.ok) {setError(result.code); return;}
    const index = viewModel.visibleItems.findIndex(item => removableIds.includes(item.id));
    const rest = viewModel.visibleItems.filter(item => !removableIds.includes(item.id)), after = rest[Math.min(Math.max(index, 0), rest.length - 1)];
    const next = after ? {id: after.id} : {reference: viewModel.selectionReference};
    show(next); focusTarget(next);
  };
  const navigate = async () => {
    if (!selected?.navigable) return;
    const result = await submission.run(() => actions.dispatchCommand({kind: "navigateToNamedRange", id: selected.id}, viewModel.revision));
    if (result?.ok) returnFocusToGrid();
    else if (result) setError(result.code);
  };

  const errorText = shownError ? t(Object.hasOwn(ERROR_KEYS, shownError) ? ERROR_KEYS[shownError as NamedRangeErrorCode]
    : "namedRanges.error.operationFailed") : null;
  const scopeLabel = (item: NamedRangeItemReadModel) => item.scope.kind === "workbook" ? t("namedRanges.scope.workbook") : item.scopeSheetName ?? "";
  const title = t("namedRanges.title");
  const counted = (key: "namedRanges.selectedCount" | "namedRanges.deleteCount", count: number) =>
    t(new Intl.PluralRules(language).select(count) === "one" ? `${key}One` : key, {count});
  const targetLine = multiple ? counted("namedRanges.selectedCount", batch.length)
    : selected ? t("inspector.target", {name: selected.name, sheet: t("namedRanges.scopeTarget", {scope: scopeLabel(selected)})})
    : t("namedRanges.new");
  // The read model summarizes a range or array value as "{...}": the field shows a placeholder for it instead.
  const shownValue = selected?.valueUnavailable ? t("namedRanges.valueUnavailable") : selected?.value === "{...}" ? "" : selected?.value ?? "";
  const textAreaClass = "min-h-16 w-full resize-y rounded-control border border-border-strong bg-surface px-2 py-2 text-control text-fg outline-none focus:border-accent focus:ring-2 focus:ring-focus/20 disabled:bg-surface-muted";

  return <UiLanguageProvider displayLanguage={displayLanguage}>
    <PanelShell label={title} title={title} target={targetLine} blockedMessage={t("inspector.draftBlockedSave")} busy={busy}
      onClose={onClose} onCollapse={onCollapse}>
      <form ref={formRef} data-testid="named-range-panel-form" className="flex min-h-0 flex-1 flex-col"
        onKeyDown={(event: KeyboardEvent<HTMLFormElement>) => {
          // Escape reverts the draft, which also lets a waiting switch proceed.
          if (event.key !== "Escape" || event.defaultPrevented || !dirty) return;
          event.preventDefault(); event.stopPropagation(); revert();
        }}
        onSubmit={event => {event.preventDefault(); void save();}}>
        {/* The body scrolls in a plain div: a scrolling fieldset drops its bottom padding and clips the last row. */}
        <div data-testid="named-range-panel-body" className="min-h-0 flex-1 overflow-y-auto">
        <fieldset disabled={busy || !viewModel.enabled} className="m-0 flex min-w-0 flex-col gap-3 border-0 p-3">
          <div className="flex min-w-0 items-center gap-2">
            <Select data-testid="named-range-filter" className="min-w-0 flex-1" value={listView.filter} aria-label={t("namedRanges.filter")}
              onChange={event => onListViewChange({...listView, filter: event.target.value as NamedRangeListFilter})}>
              {FILTERS.map(filter => <option key={filter} value={filter}>{t(`namedRanges.filter.${filter}`)}</option>)}
            </Select>
            <Button data-testid="named-range-new" onClick={() => choose({reference: viewModel.selectionReference})}>{t("namedRanges.new")}</Button>
          </div>
          <div className="flex min-w-0 items-center gap-2">
            <Select data-testid="named-range-sort" className="min-w-0 flex-1" value={listView.sort} aria-label={t("namedRanges.sort")}
              onChange={event => onListViewChange({...listView, sort: event.target.value as NamedRangeListSort})}>
              {SORTS.map(([sort, label]) => <option key={sort} value={sort}>{t(label)}</option>)}
            </Select>
            <IconButton data-testid="named-range-sort-descending" label={t("namedRanges.sortDescending")} aria-pressed={listView.descending}
              onClick={() => onListViewChange({...listView, descending: !listView.descending})}><SortDescendingIcon /></IconButton>
          </div>
          <div ref={listRef} data-testid="named-range-list" className="flex min-w-0 flex-col">
            {viewModel.visibleItems.length ? <ListBox multiple label={t("namedRanges.definedNames")} className="max-h-56"
              value={batch.map(item => item.id)} active={list?.active ?? ("id" in target ? target.id : undefined)}
              onChange={(ids, active) => choose({id: ids.length === 1 ? ids[0] : active},
                ids.length === 1 && ids[0] === active ? null : {ids, active})}
              options={viewModel.visibleItems.map(item => ({value: item.id, label: <span data-testid="named-range-row" className="flex min-w-0 items-baseline gap-2">
                <span className="min-w-0 flex-1 truncate font-medium">{item.name}</span>
                <span className="min-w-0 max-w-[50%] truncate font-mono text-caption text-fg-muted">{item.reference}</span>
                <span className="shrink-0 text-caption text-fg-muted">{scopeLabel(item)}</span>
              </span>}))} />
              : <p className="py-4 text-center text-control text-fg-muted">{t("namedRanges.empty")}</p>}
          </div>
          {multiple ? <div className="flex min-w-0 flex-col gap-3 border-t border-border pt-3" data-testid="named-range-batch">
            <p className="text-control text-fg">{counted("namedRanges.selectedCount", batch.length)}</p>
            {removableIds.length < batch.length ? <p className="text-caption text-fg-muted">{t("namedRanges.batchKept")}</p> : null}
            {errorText ? <InlineError data-testid="named-range-error">{errorText}</InlineError> : null}
            <div><Button size="sm" variant="danger-subtle" data-testid="named-range-delete-batch" disabled={!removableIds.length || dirty}
              onClick={() => void removeBatch()}>{counted("namedRanges.deleteCount", removableIds.length)}</Button></div>
          </div> : <div className="flex min-w-0 flex-col gap-3 border-t border-border pt-3" data-testid="named-range-editor">
            {/* The name's actions lead the editor, so they stay in view above the fields. */}
            {selected ? <div className="flex flex-wrap gap-2">
              <Button size="sm" variant="danger-subtle" disabled={!selected.removable || dirty} onClick={() => void remove()}>{t("namedRanges.delete")}</Button>
              <Button size="sm" data-testid="named-range-navigate" disabled={!selected.navigable} onClick={() => void navigate()}>{t("namedRanges.goTo")}</Button>
            </div> : null}
            <Field label={t("namedRanges.name")}>
              <TextInput ref={nameRef} data-testid="named-range-name" className="w-full" value={value.name} disabled={!editable}
                aria-invalid={shownError !== null && NAME_ERRORS.has(shownError)} onChange={event => update({name: event.target.value})} />
            </Field>
            <Field label={t("namedRanges.scope")}>
              <Select data-testid="named-range-scope" className="w-full" value={value.scope} disabled={!!selected}
                onChange={event => update({scope: event.target.value as Scope})}>
                <option value="workbook">{t("namedRanges.scope.workbook")}</option>
                {viewModel.sheets.map(sheet => <option key={sheet.id} value={`worksheet:${sheet.id}`}>{t("namedRanges.scope.worksheet")}: {sheet.name}</option>)}
              </Select>
            </Field>
            <ReferenceField pick={referencePick} disabled={!definitionEditable} cancelLabel={t("namedRanges.cancelPicking")}
              doneLabel={t("namedRanges.donePicking")} inputTestId="named-range-reference" monospace size="md"
              invalid={shownError !== null && REFERENCE_ERRORS.has(shownError)} label={t("namedRanges.reference")}
              pickLabel={t("namedRanges.pickReference")} pickTestId="named-range-reference-pick"
              // The picking field shows the live reference; typing resumes once the pick ends.
              readOnly={referencePick.picking} value={value.reference} onValueChange={reference => update({reference})} />
            <Field label={t("namedRanges.value")}>
              <TextInput data-testid="named-range-value" className="w-full" readOnly value={shownValue}
                placeholder={selected?.value === "{...}" ? t("namedRanges.valueMultiple") : undefined} />
            </Field>
            <Field label={t("namedRanges.comment")}>
              <textarea data-testid="named-range-comment" className={textAreaClass} value={value.comment} disabled={!definitionEditable}
                maxLength={255} onChange={event => update({comment: event.target.value})} />
            </Field>
            {selected && (selected.managedBy === "table" || !selected.editable)
              ? <p className="rounded-control bg-warning-subtle px-3 py-2 text-control text-warning">
                {t(selected.managedBy === "table" ? "namedRanges.tableHint" : "namedRanges.generatedHint")}</p> : null}
            {errorText ? <InlineError data-testid="named-range-error">{errorText}</InlineError> : null}
          </div>}
        </fieldset>
        </div>
        {/* Several selected names have nothing to save: the batch delete is the only action. */}
        {multiple ? null : <div className="flex shrink-0 justify-end gap-2 border-t border-border px-3 py-2">
          <Button variant="ghost" data-testid="named-range-cancel" onClick={onCancel}>{t("namedRanges.cancel")}</Button>
          <Button type="submit" variant="primary" data-testid="named-range-save" disabled={!canSave || busy}>{t("namedRanges.save")}</Button>
        </div>}
      </form>
    </PanelShell>
  </UiLanguageProvider>;
}
