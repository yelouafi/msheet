import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore, type MutableRefObject, type ReactNode} from "react";
import type {WorkbookSession} from "./spreadsheet-ui-session";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import {Button} from "./kit/Button";
import {ToolButton} from "./toolbar-primitives";
import {ChevronUpIcon} from "./icons";
import {getWorkbookShortcutLabel} from "./workbook-shortcuts";
import type {WorkbookPersistenceState} from "../browser-persistence/workbook-session-persistence";

const NAME_INPUT_MIN_WIDTH = 120, NAME_INPUT_MAX_WIDTH = 200;

/** A workbook's linked disk file: its name, and whether it holds the version saved in this browser. */
export interface WorkbookFileLinkState {readonly name: string; readonly upToDate: boolean}

/**
 * The header's save state text (and its tooltip): the browser copy's state, and the linked file's when there is one.
 * `saveShortcut` is the Save shortcut's label, which the tooltip names while the file is behind.
 */
export function workbookSaveStateText(state: Exclude<WorkbookPersistenceState, "idle">, fileLink: WorkbookFileLinkState | null | undefined,
  t: (key: UiMessageKey, values?: Record<string, string>) => string, saveShortcut = "Ctrl+S"): {text: string; detail: string} {
  const detail = fileLink ? t("workbook.linkedFileDetail", {fileName: fileLink.name})
    : t("workbook.savedInBrowserDetail", {path: `${t("menu.file")} > ${t("file.saveAs")}…`});
  if (state === "error") return {text: t("workbook.saveError"), detail};
  if (state === "saving") return {text: t("workbook.saving"), detail};
  if (!fileLink) return {text: t("workbook.savedInBrowser"), detail};
  if (fileLink.upToDate) return {text: t("workbook.savedToFile", {fileName: fileLink.name}), detail};
  // Short enough to stay readable in the header; the tooltip says where the changes are and how to write the file.
  return {text: t("workbook.savedNotInFile", {fileName: fileLink.name}),
    detail: t("workbook.notInFileDetail", {fileName: fileLink.name, shortcut: saveShortcut})};
}

/**
 * The title and menu row (docs/ui-shell.md, "Shell layout"): workbook name, the menu bar, autosave state and Hide
 * menus. The session owns the name and qualifier rewrite; this component owns the input draft. The save state comes from the host's persistence; a failure's Retry lives in the message area banner, and
 * here (`onRetrySave`) only while that banner waits behind another notice.
 *
 * While the name is being edited, `nameDraft` holds a commit of the draft (the Enter path) for Save: it resolves
 * whether the name is committed (or unchanged); a rejected name keeps the field open with its error. It is cleared when
 * the row unmounts (Hide menus), so nothing commits a draft that is gone.
 */
export function WorkbookIdentityHeader({session, workbookName, displayLanguage, onError, persistenceState, onRetrySave, nameDraft, fileLink, menuBar, onHideMenus, hideMenusDisabled}: {
  session: WorkbookSession; workbookName?: string; displayLanguage?: DisplayLanguageSetting;
  onError: (error: unknown) => void; persistenceState?: WorkbookPersistenceState; onRetrySave?: () => void;
  nameDraft?: MutableRefObject<(() => Promise<boolean>) | null>;
  /** The linked disk file (Save writes it); the state then says whether the file holds the saved version. */
  fileLink?: WorkbookFileLinkState | null;
  /** The menu bar, between the name and the save state. */
  menuBar?: ReactNode;
  /** Hide menus (View > Menus): removes this row; disabled when the command is (during a cell edit). */
  onHideMenus?: () => void; hideMenusDisabled?: boolean;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const {t} = getUiStrings(displayLanguage);
  const name = snapshot.workbook.settings.workbookName ?? workbookName ?? t("workbook.untitled");
  const [editing, setEditing] = useState(false), [draft, setDraft] = useState(name);
  const [pending, setPending] = useState(false), [error, setError] = useState<string>();
  // The rename field opens at the name's rendered width (within bounds), so the menu bar beside it does not move.
  const [inputWidth, setInputWidth] = useState(NAME_INPUT_MAX_WIDTH);
  const input = useRef<HTMLInputElement>(null), button = useRef<HTMLButtonElement>(null), row = useRef<HTMLElement>(null);
  const busy = useRef(false), active = useMountedRef(), cancelled = useRef(false), inFlight = useRef<Promise<boolean>>(undefined);
  useEffect(() => {if (editing) {input.current?.focus(); input.current?.select();}}, [editing]);
  const finish = (restoreFocus: boolean) => {
    setEditing(false);
    // Back to the name, unless focus moved on meanwhile (a commit that waited while the user opened the finder).
    if (restoreFocus) requestAnimationFrame(() => {
      const focus = document.activeElement;
      if (active.current && (!focus || focus === document.body || row.current?.contains(focus))) button.current?.focus();
    });
  };
  /** Resolves whether the name is committed or unchanged; a commit already running is shared. */
  const commit = (restoreFocus: boolean): Promise<boolean> => {
    if (busy.current) return inFlight.current ?? Promise.resolve(false);
    if (cancelled.current) return Promise.resolve(true);
    const next = draft.trim() || t("workbook.untitled");
    if (next === name) {finish(restoreFocus); return Promise.resolve(true);}
    busy.current = true; setPending(true); setError(undefined);
    const running = session.execute({kind: "workbook.setSettings", settings: {workbookName: next}}).then(result => {
      if (!active.current) return false;
      if (result.status === "rejected") {setError(result.message); return false;}
      if (result.status === "committed" || result.status === "unchanged") {finish(restoreFocus); return true;}
      return false;
    }, (failure: unknown) => {if (active.current) {setError(String(failure)); onError(failure);} return false;})
      .finally(() => {busy.current = false; inFlight.current = undefined; if (active.current) setPending(false);});
    inFlight.current = running;
    return running;
  };
  useLayoutEffect(() => {
    if (!nameDraft) return undefined;
    nameDraft.current = editing ? () => commit(true) : null;
    return () => {nameDraft.current = null;};
  });
  const saveState = persistenceState && persistenceState !== "idle" ? workbookSaveStateText(persistenceState, fileLink, t, getWorkbookShortcutLabel("file-save")) : null;
  // One row that never wraps: the name and the save state truncate, the menu bar keeps its width, and Hide menus lines
  // up with the toolbar's right edge. A rename error shows below it (the row grows while it does).
  return <header ref={row} data-testid="workbook-title-row" className="flex min-h-9 shrink-0 flex-col justify-center border-b border-border bg-surface px-2 py-1">
    <div className="flex min-w-0 items-center gap-2">
    <span aria-hidden className="flex h-6 w-6 shrink-0 items-center justify-center rounded-md bg-accent text-xs font-bold text-accent-fg">M</span>
    {editing ? <input ref={input} data-testid="workbook-name-input" aria-label={t("workbook.name")}
      aria-invalid={!!error} aria-describedby={error ? "workbook-name-error" : undefined} readOnly={pending} value={draft}
      style={{width: inputWidth}} className="h-7 min-w-0 rounded border border-accent px-2 text-sm"
      onChange={event => setDraft(event.target.value)} onBlur={() => void commit(false)}
      onKeyDown={event => {
        if (event.nativeEvent.isComposing) return;
        if (event.key === "Enter") {event.preventDefault(); void commit(true);}
        if (event.key === "Escape" && !busy.current) {event.preventDefault(); cancelled.current = true; setError(undefined); finish(true);}
      }} /> : <button ref={button} type="button" data-testid="workbook-name" aria-label={t("workbook.rename", {name})}
      title={t("workbook.rename", {name})} className="min-w-0 max-w-[200px] truncate rounded px-2 py-1 text-left text-sm font-medium hover:bg-surface-hover"
      onClick={() => {
        const width = button.current?.getBoundingClientRect().width ?? NAME_INPUT_MAX_WIDTH;
        setInputWidth(Math.min(NAME_INPUT_MAX_WIDTH, Math.max(NAME_INPUT_MIN_WIDTH, width)));
        cancelled.current = false; setDraft(name); setError(undefined); setEditing(true);}}>{name}</button>}
    {menuBar}
    <span aria-hidden className="min-w-0 flex-1" />
    {/* `data-save-state` is the stable hook tests wait on; the text is for people. Focusable so keyboard users reach
        the explanation in its title. */}
    {saveState ? <span role="status" tabIndex={0} data-testid="workbook-save-state" data-save-state={persistenceState}
      data-file-state={fileLink ? fileLink.upToDate ? "saved" : "behind" : undefined} title={saveState.detail}
      className={`min-w-0 max-w-[50%] truncate whitespace-nowrap rounded text-caption focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-focus ${persistenceState === "error" ? "font-medium text-danger" : "text-fg-muted"}`}>
      {saveState.text}
    </span> : null}
    {onRetrySave ? <Button size="sm" className="shrink-0" data-testid="workbook-header-retry-save"
      disabled={persistenceState === "saving"} onClick={onRetrySave}>{t("workbook.retrySave")}</Button> : null}
    {onHideMenus ? <ToolButton testId="workbook-hide-menus" commandId="view-menus" className="shrink-0" title={t("view.hideMenus")}
      shortcut={getWorkbookShortcutLabel("view-menus")} disabled={hideMenusDisabled} onClick={onHideMenus}><ChevronUpIcon /></ToolButton> : null}
    </div>
    {error ? <span id="workbook-name-error" role="alert" className="text-sm text-danger">{error}</span> : null}
  </header>;
}
