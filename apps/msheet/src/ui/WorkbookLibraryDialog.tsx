import {WorkbookMessageBanner} from "./WorkbookMessageBanner";
import {workbookOpenRefusalReason} from "../workbook-open-error";
import {workbookLibraryProblem} from "./workbook-library-problem";
import {useEffect, useMemo, useRef, useState, type KeyboardEvent} from "react";
import type {WorkbookLibraryEntry} from "../browser-persistence/workbook-library";
import {WorkbookLibraryConflict} from "../browser-persistence/workbook-library";
import {WorkbookLibrarySaveError} from "../browser-persistence/workbook-library-host";
import {getUiStrings} from "./ui-messages";
import {workbookFileStem, workbookLibraryLabel} from "./workbook-library-label";
import {DEFAULT_LIBRARY_SORT, formatStoredSize, libraryEntryRows, libraryRows, libraryTimeFormat, nextLibrarySort, workbookSourceKind,
  type WorkbookLibrarySort, type WorkbookLibrarySortColumn} from "./workbook-library-rows";
import {appMenuLabel} from "./app-menu-schema";
import type {DisplayLanguageSetting} from "./display-language";
import {useMountedRef} from "./use-mounted-ref";
import {MoreIcon} from "./icons";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Badge} from "./kit/Badge";
import {Button, IconButton} from "./kit/Button";
import {DataTable, DataTableCell, DataTableHead, DataTableHeaderCell, DataTableRow} from "./kit/DataTable";
import {MenuItem} from "./kit/Menu";
import {OWN_ESCAPE_ATTRIBUTE} from "./kit/Popover";
import {PopoverMenu} from "./kit/PopoverMenu";
import {TextInput} from "./kit/inputs";
import {useSessionSubmit} from "./kit/use-session-submit";

export interface WorkbookLibraryControls {
  activeId: string;
  list(): Promise<WorkbookLibraryEntry[]>;
  open(id: string): Promise<void>;
  rename(id: string, name: string): Promise<void>;
  duplicate(id: string, name: string): Promise<void>;
  remove(id: string): Promise<void>;
  download(id: string): Promise<void>;
  reloadSaved(): Promise<void>;
  saveAsNew(): Promise<void>;
  /** IDs of the workbooks linked to a disk file (Save writes it): their source reads "Linked file". */
  linkedIds?(): Promise<readonly string[]>;
}

type Translate = ReturnType<typeof getUiStrings>["t"];
const sourceLabels = {excel: "library.sourceExcel", msheet: "library.sourceMsheet", created: "library.sourceCreated"} as const;
const ROW_ACTIONS_ATTRIBUTE = "data-row-actions";
const ownEscape = {[OWN_ESCAPE_ATTRIBUTE]: ""};
/** An Escape the IME uses to cancel composition, which no handler here acts on. */
const imeEscape = (event: KeyboardEvent<HTMLElement>) => event.nativeEvent.isComposing || event.keyCode === 229;

/** A row's overflow menu: Rename, Duplicate, Download and Delete. */
function LibraryRowMenu({name, disabled, t, onRename, onDuplicate, onDownload, onDelete}: {
  name: string; disabled: boolean; t: Translate; onRename(): void; onDuplicate(): void; onDownload(): void; onDelete(): void;
}) {
  const anchor = useRef<HTMLButtonElement>(null), [open, setOpen] = useState(false), label = t("library.moreActions", {name});
  return <>
    <IconButton ref={anchor} size="sm" label={label} {...{[ROW_ACTIONS_ATTRIBUTE]: ""}} aria-haspopup="menu" aria-expanded={open && !disabled}
      disabled={disabled} onClick={() => setOpen(value => !value)}><MoreIcon /></IconButton>
    <PopoverMenu open={open && !disabled} anchorRef={anchor} onClose={() => setOpen(false)} label={label} align="end" popoverClassName="w-44">
      <MenuItem shortcut="F2" onClick={onRename}>{t("library.rename")}</MenuItem>
      <MenuItem onClick={onDuplicate}>{t("library.duplicate")}</MenuItem>
      <MenuItem onClick={onDownload}>{t("library.download")}</MenuItem>
      <MenuItem destructive shortcut={t("library.shortcutDelete")} onClick={onDelete}>{t("library.delete")}</MenuItem>
    </PopoverMenu>
  </>;
}

/**
 * Workbooks stored in this browser, as a searchable, sortable table. It closes by Close or Escape (not while an action
 * runs; Escape in a non-empty search box clears it first, and in an inline rename or delete confirmation cancels it)
 * and returns focus to its opener.
 */
export function WorkbookLibraryDialog({library, displayLanguage, onClose, onNewWorkbook, onImport, onRetrySave}: {
  library: WorkbookLibraryControls; displayLanguage?: DisplayLanguageSetting; onClose(): void;
  onNewWorkbook(): Promise<void> | void; onImport(): void; onRetrySave?: () => void;
}) {
  const {t, language} = getUiStrings(displayLanguage);
  const [entries, setEntries] = useState<WorkbookLibraryEntry[]>([]), [loading, setLoading] = useState(true);
  const [linked, setLinked] = useState<ReadonlySet<string>>(new Set());
  const [openRefusal, setOpenRefusal] = useState<{name: string; failure: unknown}>();
  const [renameId, setRenameId] = useState<string>(), [draft, setDraft] = useState("");
  const [deleteId, setDeleteId] = useState<string>();
  const [discard, setDiscard] = useState(false);
  const [query, setQuery] = useState(""), [sort, setSort] = useState<WorkbookLibrarySort>(DEFAULT_LIBRARY_SORT);
  const mounted = useMountedRef(), dialog = useRef<ModalDialogHandle>(null), first = useRef<HTMLButtonElement>(null), search = useRef<HTMLInputElement>(null);
  const label = (entry: WorkbookLibraryEntry) => workbookLibraryLabel(entry, t("workbook.untitled"));
  const problem = (failure: unknown) => workbookLibraryProblem(failure, t);
  const submission = useSessionSubmit({toError: problem}), {busy, error, setError} = submission;
  // The badges are secondary: a failed read leaves the sources as they are.
  const loadLinked = () => library.linkedIds?.().then(ids => new Set(ids), () => null) ?? Promise.resolve(null);
  const refresh = async () => {
    const [next, ids] = await Promise.all([library.list(), loadLinked()]);
    if (mounted.current) {setEntries(next); if (ids) setLinked(ids);}
  };
  useEffect(() => {
    let cancelled = false;
    const load = () => {
      void loadLinked().then(ids => {if (!cancelled && ids) setLinked(ids);});
      void library.list().then(next => {if (!cancelled) {setEntries(next); setLoading(false);}}).catch(failure => {if (!cancelled) {setError(problem(failure)); setLoading(false);}});
    };
    load(); window.addEventListener("focus", load);
    return () => {cancelled = true; window.removeEventListener("focus", load);};
  }, [library.activeId]);
  const untitled = t("workbook.untitled");
  const rows = useMemo(() => libraryRows(libraryEntryRows(entries, untitled), query, sort, language), [entries, query, sort, language, untitled]);
  const formatTime = useMemo(() => libraryTimeFormat(language), [language]);
  const filtering = query.trim() !== "";
  const run = async (handler: () => Promise<void> | void, openName?: string) => {
    if (submission.isBusy()) return;
    setOpenRefusal(undefined);
    // A failed open (other than a conflict or a save failure) is reported as a refusal banner; other failures as the error.
    await submission.run(async () => {
      try {await handler();}
      catch (failure) {
        if (openName === undefined || failure instanceof WorkbookLibraryConflict || failure instanceof WorkbookLibrarySaveError) throw failure;
        if (mounted.current) setOpenRefusal({name: openName, failure});
        return;
      }
      if (mounted.current) {setRenameId(undefined); setDeleteId(undefined); await refresh();}
    });
  };
  const openEntry = (entry: WorkbookLibraryEntry) => {
    if (entry.id !== library.activeId && !submission.isBusy()) void run(() => library.open(entry.id), label(entry));
  };
  // Leaving an inline rename or delete confirmation puts focus back on the row's overflow button.
  const focusRowActions = (id: string) => requestAnimationFrame(() =>
    document.querySelector<HTMLElement>(`[data-testid="workbook-library"] [data-workbook-id="${id}"] [${ROW_ACTIONS_ATTRIBUTE}]`)?.focus());
  const sortBy = (column: WorkbookLibrarySortColumn) => setSort(current => nextLibrarySort(current, column));
  const sortOf = (column: WorkbookLibrarySortColumn) => sort.column === column ? sort.direction : undefined;
  // The inline rename field and delete confirmation take focus once, when they start: a row the search filter hides
  // and shows again keeps its unfinished rename without pulling focus out of the search box.
  const focusOnMount = useRef<string | undefined>(undefined);
  const startRename = (entry: WorkbookLibraryEntry, name: string) => {setDeleteId(undefined); setDraft(name); setRenameId(entry.id); focusOnMount.current = `rename:${entry.id}`;};
  const startDelete = (entry: WorkbookLibraryEntry) => {setRenameId(undefined); setDeleteId(entry.id); focusOnMount.current = `delete:${entry.id}`;};
  const cancelRename = (id: string) => {setRenameId(undefined); focusRowActions(id);};
  const cancelDelete = (id: string) => {setDeleteId(undefined); focusRowActions(id);};
  const focusOnce = (key: string) => (node: HTMLElement | null) => {if (node && focusOnMount.current === key) {focusOnMount.current = undefined; node.focus();}};
  const close = () => dialog.current?.close();
  return <ModalDialog ref={dialog} testId="workbook-library" size="xl" fillHeight busy={busy} title={t("library.title")} description={t("library.localHint")}
    initialFocusRef={search} canClose={() => !submission.isBusy()} onClose={onClose}
    footer={<Button ref={first} disabled={busy} onClick={close}>{t("library.close")}</Button>}>
    <div className="my-4 flex flex-wrap items-center gap-2">
      <Button variant="primary" disabled={busy || loading} onClick={() => void run(onNewWorkbook)}>{t("file.newWorkbook")}</Button>
      <Button disabled={busy} onClick={() => {close(); onImport();}}>{appMenuLabel(t("file.openWorkbook"), true)}</Button>
      <TextInput ref={search} type="search" aria-label={t("library.search")} placeholder={t("library.search")} className="ml-auto w-56" value={query}
        {...(query ? {[OWN_ESCAPE_ATTRIBUTE]: ""} : {})} onChange={event => setQuery(event.target.value)}
        onKeyDown={event => {if (event.key === "Escape" && query && !imeEscape(event)) {event.preventDefault(); setQuery("");}}} />
    </div>
    {openRefusal ? <WorkbookMessageBanner name={openRefusal.name} displayLanguage={displayLanguage}
      message={name => t("file.openRefusal", {name, reason: workbookOpenRefusalReason(openRefusal.failure, t)})}
      onDismiss={() => {setOpenRefusal(undefined); first.current?.focus();}} /> : null}
    {error ? <div role="alert" className="mb-3 rounded-control bg-danger-subtle p-3 text-control text-danger"><p>{error}</p>
      <div className="mt-2 flex flex-wrap gap-2">
        {onRetrySave ? <Button variant="ghost" size="sm" disabled={busy} onClick={() => {onRetrySave();}}>{t("library.retrySave")}</Button> : null}
        <Button variant="ghost" size="sm" disabled={busy} onClick={() => void run(() => library.saveAsNew())}>{t("library.saveAsNew")}</Button>
        <Button variant="ghost" size="sm" disabled={busy} onClick={() => setDiscard(true)}>{t("library.reloadSaved")}</Button>
      </div>
      {discard ? <div className="mt-3"><p>{t("library.discardConfirm")}</p><div className="mt-2 flex gap-2">
        <Button size="sm" disabled={busy} onClick={() => void run(() => library.reloadSaved())}>{t("library.reloadSaved")}</Button>
        <Button size="sm" disabled={busy} onClick={() => setDiscard(false)}>{t("library.cancel")}</Button>
      </div></div> : null}
    </div> : null}
    {loading ? <p className="text-control text-fg-muted">{t("library.loading")}</p> : <>
      {filtering && rows.length ? <p role="status" className="mb-1 text-caption text-fg-muted">{t("library.matchCount", {count: rows.length, total: entries.length})}</p> : null}
      {filtering && !rows.length ? <p role="status" className="py-6 text-center text-control text-fg-muted">{t("library.noMatch", {query: query.trim()})}</p>
        : <DataTable label={t("library.title")} testId="library-table" className="flex-1">
          <DataTableHead>
            <DataTableHeaderCell sort={sortOf("name")} onSort={() => sortBy("name")}>{t("library.columnName")}</DataTableHeaderCell>
            <DataTableHeaderCell className="w-px">{t("library.columnSource")}</DataTableHeaderCell>
            <DataTableHeaderCell className="w-px" sort={sortOf("updated")} onSort={() => sortBy("updated")}>{t("library.columnUpdated")}</DataTableHeaderCell>
            <DataTableHeaderCell className="w-px" numeric>{t("library.columnSize")}</DataTableHeaderCell>
            <DataTableHeaderCell className="w-px" hideLabel>{t("library.columnActions")}</DataTableHeaderCell>
          </DataTableHead>
          <tbody>{rows.map(({entry, label: name, originalFileName: fileName}) => {
            const current = entry.id === library.activeId, editing = renameId === entry.id || deleteId === entry.id;
            return <DataTableRow key={entry.id} data-testid="library-entry" data-workbook-id={entry.id} tabIndex={editing ? undefined : 0}
              onDoubleClick={event => {if (!editing && !(event.target as Element).closest("button, input, form")) openEntry(entry);}}
              onKeyDown={event => {
                if (event.target !== event.currentTarget) return;
                if (event.key === "Enter") {event.preventDefault(); openEntry(entry);}
                else if ((event.key === "F2" || event.key === "Delete") && !submission.isBusy()) {
                  event.preventDefault();
                  if (event.key === "F2") startRename(entry, name); else startDelete(entry);
                }
              }}>
              {renameId === entry.id ? <DataTableCell colSpan={5}>
                <form className="flex gap-2" {...ownEscape} onSubmit={event => {event.preventDefault(); void run(() => library.rename(entry.id, draft));}}
                  onKeyDown={event => {if (event.key === "Escape" && !imeEscape(event)) {event.preventDefault(); cancelRename(entry.id);}}}>
                  <TextInput ref={focusOnce(`rename:${entry.id}`)} aria-label={t("workbook.name")} className="flex-1" value={draft} disabled={busy} onChange={event => setDraft(event.target.value)} />
                  <Button type="submit" variant="primary" size="sm" disabled={busy || !draft.trim()}>{t("library.saveName")}</Button>
                  <Button variant="ghost" size="sm" disabled={busy} onClick={() => cancelRename(entry.id)}>{t("library.cancel")}</Button>
                </form>
              </DataTableCell> : deleteId === entry.id ? <DataTableCell colSpan={5}>
                <div className="flex flex-wrap items-center gap-2" {...ownEscape}
                  onKeyDown={event => {if (event.key === "Escape" && !imeEscape(event)) {event.preventDefault(); cancelDelete(entry.id);}}}><p className="mr-auto">{t("library.deleteConfirm", {name})}</p>
                  <Button variant="danger" size="sm" disabled={busy} onClick={() => void run(() => library.remove(entry.id))}>{t("library.delete")}</Button>
                  <Button ref={focusOnce(`delete:${entry.id}`)} size="sm" disabled={busy} onClick={() => cancelDelete(entry.id)}>{t("library.cancel")}</Button></div>
              </DataTableCell> : <>
                <DataTableCell className="w-full max-w-0"><div className="flex min-w-0 items-center gap-2">
                  <span data-testid="library-entry-name" className="min-w-0 truncate font-medium" title={name}>{name}</span>
                  {current ? <Badge tone="accent">{t("library.current")}</Badge> : null}
                </div>
                {/* Tells apart workbooks of the same name opened from different files. */}
                {fileName && workbookFileStem(fileName) !== name
                  ? <p data-testid="library-entry-file" className="truncate text-caption text-fg-muted" title={fileName}>{fileName}</p> : null}
                </DataTableCell>
                <DataTableCell className="whitespace-nowrap"><Badge title={fileName ?? undefined}>
                  {t(linked.has(entry.id) ? "library.sourceLinked" : sourceLabels[workbookSourceKind(fileName)])}</Badge></DataTableCell>
                <DataTableCell className="whitespace-nowrap">{formatTime(entry.updatedAt)}</DataTableCell>
                <DataTableCell numeric className="whitespace-nowrap">{entry.size === null ? "—" : formatStoredSize(entry.size, language)}</DataTableCell>
                <DataTableCell className="whitespace-nowrap"><div className="flex items-center justify-end gap-1">
                  <Button size="sm" disabled={busy || current} onClick={() => openEntry(entry)}>{t("library.open")}</Button>
                  <LibraryRowMenu name={name} disabled={busy} t={t}
                    onRename={() => startRename(entry, name)}
                    onDuplicate={() => void run(() => library.duplicate(entry.id, t("library.copyName", {name})))}
                    onDownload={() => void run(() => library.download(entry.id)).then(() => focusRowActions(entry.id))}
                    onDelete={() => startDelete(entry)} />
                </div></DataTableCell>
              </>}
            </DataTableRow>;
          })}</tbody>
        </DataTable>}
    </>}
  </ModalDialog>;
}
