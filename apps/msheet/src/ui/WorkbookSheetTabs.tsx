import {AddIcon, ChevronLeftIcon, ChevronRightIcon, SheetListIcon} from "./icons";
import {isWhiteDocumentColor} from "./controls/color-picker-primitives";
import {useMountedRef} from "./use-mounted-ref";
import {WorkbookAllSheetsMenu} from "./WorkbookAllSheetsMenu";
import {WorkbookSheetFeedback} from "./WorkbookSheetFeedback";
import {useWorkbookSheetTabScroll} from "./use-workbook-sheet-tab-scroll";
import {WorkbookSheetNameInput} from "./WorkbookSheetNameInput";
import {WorkbookSheetDialog, WorkbookSheetTabMenu} from "./WorkbookSheetTabMenu";
import {useSurfaceModalHost} from "./surface-modal-host";
import {useWorkbookSheetTabPointer} from "./use-workbook-sheet-tab-pointer";
import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookSheetTabs({session, displayLanguage, onOutcome, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (outcome: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetTabsReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const tabs = useRef<HTMLDivElement>(null), pending = useRef(false), mounted = useMountedRef();
  const tabScroll = useWorkbookSheetTabScroll(tabs, model.activeSheetId, JSON.stringify(model.sheetTabs.map(sheet => [sheet.id, sheet.name])));
  const currentSession = useRef(session); currentSession.current = session;
  const reportOutcome = (result: WorkbookInteractionResult) => {if (mounted.current && currentSession.current === session) onOutcome(result);};
  const allSheetsButton = useRef<HTMLButtonElement>(null);
  const [allSheetsOpen, setAllSheetsOpen] = useState(false);
  const drag = useWorkbookSheetTabPointer(session, tabs, onOutcome, onError);
  const [busy, setBusy] = useState(false);
  const [editingId, setEditingId] = useState<string>();
  const [menu, setMenu] = useState<{sheetId: string; x: number; y: number}>();
  const host = useSurfaceModalHost(), sheetDialog = host.modal?.id === "sheetDialog" ? host.modal.args : undefined;
  const focusTabNow = (sheetId?: string) => {
    if (!mounted.current) return;
    const controls = Array.from(tabs.current?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? []);
    (controls.find(tab => tab.dataset.sheetId === sheetId) ?? controls.find(tab => tab.getAttribute("aria-selected") === "true"))?.focus();
  };
  const focusTab = (sheetId?: string) => requestAnimationFrame(() => focusTabNow(sheetId));
  useEffect(() => {
    if (editingId && (snapshot.editing || !model.sheetTabs.some(sheet => sheet.id === editingId))) {setEditingId(undefined); focusTab();}
    if (menu && (snapshot.editing || !model.sheetTabs.some(sheet => sheet.id === menu.sheetId))) {setMenu(undefined); focusTab();}
    if (sheetDialog && (snapshot.editing || !model.sheetTabs.some(sheet => sheet.id === sheetDialog.sheetId))) {host.close("sheetDialog"); focusTab();}
  }, [snapshot.editing, model.sheetTabs, editingId, menu, sheetDialog]);
  const rename = (sheetId: string) => {if (!session.snapshot().editing) {setMenu(undefined); setAllSheetsOpen(false); setEditingId(sheetId);}};
  const activate = (sheetId: string) => {try {session.activateSheet(sheetId);} catch (error) {onError(error);}};
  const add = async () => {
    if (pending.current) return;
    pending.current = true; setBusy(true);
    try {
      const result = await session.createSheet(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName);
      if (mounted.current) onOutcome(result);
    } catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <><div className="flex shrink-0 items-center border-t border-border-strong bg-surface-muted" data-testid="workbook-sheet-tabs">
    <div className="relative shrink-0">
      <button ref={allSheetsButton} type="button" data-testid="workbook-all-sheets" aria-label={t("sheet.allSheets")} title={t("sheet.allSheets")} aria-haspopup="menu" aria-expanded={allSheetsOpen}
        className="flex h-11 items-center px-2 hover:bg-surface-active" onClick={() => {setMenu(undefined); setAllSheetsOpen(value => !value);}}><SheetListIcon /></button>
      <WorkbookAllSheetsMenu session={session} displayLanguage={displayLanguage} anchorRef={allSheetsButton} open={allSheetsOpen}
        onClose={() => setAllSheetsOpen(false)} onSelect={sheetId => {activate(sheetId); setAllSheetsOpen(false); focusTab(sheetId);}} />
    </div>
    <button type="button" className="flex h-11 shrink-0 items-center px-3 hover:bg-surface-active disabled:opacity-40" aria-label={t("sheet.add")} title={t("sheet.add")}
      disabled={busy || !!snapshot.editing} onClick={() => {void add();}}><AddIcon /></button>
    <button type="button" aria-label={t("sheet.scrollLeft")} title={t("sheet.scrollLeft")} disabled={!tabScroll.left} onClick={() => tabScroll.scroll("left")}
      className="flex shrink-0 items-center self-stretch px-1.5 text-fg-muted hover:bg-surface-active disabled:opacity-30"><ChevronLeftIcon /></button>
    <div ref={tabs} role="tablist" aria-label={t("sheet.tabs")} aria-describedby="sheet-tabs-keyboard-hint" className="flex min-w-0 flex-1 select-none overflow-x-auto"
      onKeyDown={event => {
        const controls = Array.from(tabs.current?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? []);
        const index = controls.indexOf(event.target as HTMLButtonElement);
        if (index < 0) return;
        const sheetId = controls[index].dataset.sheetId!;
        if (event.key === "F2") {event.preventDefault(); rename(sheetId); return;}
        if (event.key === "ContextMenu" || (event.key === "F10" && event.shiftKey)) {
          event.preventDefault(); const rect = controls[index].getBoundingClientRect();
          setAllSheetsOpen(false); setMenu({sheetId, x: rect.left, y: rect.top}); return;
        }
        const target = event.key === "Home" ? 0 : event.key === "End" ? controls.length - 1
          : event.key === "ArrowLeft" ? (index + controls.length - 1) % controls.length
          : event.key === "ArrowRight" ? (index + 1) % controls.length : -1;
        if (target < 0) return;
        event.preventDefault(); controls[target].focus(); controls[target].click();
      }}>
      {model.sheetTabs.map(sheet => <div key={sheet.id} className="relative flex shrink-0">
        {drag.preview?.beforeSheetId === sheet.id ? <span aria-hidden data-testid="sheet-tab-drop-indicator" className="pointer-events-none absolute inset-y-0 left-0 w-0.5 bg-accent" /> : null}
        {editingId === sheet.id ? <WorkbookSheetNameInput key={sheet.id} session={session} sheetId={sheet.id} name={sheet.name} displayLanguage={displayLanguage}
          onClose={restore => {setEditingId(undefined); if (restore) focusTab(sheet.id);}} onOutcome={onOutcome} onError={onError} /> : <button role="tab" type="button" aria-selected={sheet.id === model.activeSheetId}
        tabIndex={sheet.id === model.activeSheetId ? 0 : -1} data-sheet-id={sheet.id} data-dragging={drag.preview?.sheetId === sheet.id ? "true" : undefined}
        className={`max-w-[180px] shrink-0 truncate touch-pan-y cursor-grab border-r border-border px-4 py-2 text-sm ${sheet.id === model.activeSheetId ? "bg-surface font-semibold text-accent-hover" : "hover:bg-surface-active"}`}
        onDoubleClick={() => rename(sheet.id)}
        onContextMenu={event => {event.preventDefault(); setAllSheetsOpen(false); setEditingId(undefined); setMenu({sheetId: sheet.id, x: event.clientX, y: event.clientY});}}
        onPointerDown={event => {if (!editingId && !menu) drag.begin(event, sheet.id);}}
        onClick={event => {if (drag.suppressClick(sheet.id, event.detail)) {event.preventDefault(); return;} activate(sheet.id);}}>{sheet.name}{sheet.color ? <span aria-hidden data-testid="sheet-tab-color-indicator" data-color={sheet.color}
          className="pointer-events-none absolute inset-x-0 bottom-0 h-[3px]" style={{backgroundColor: sheet.color, boxShadow: isWhiteDocumentColor(sheet.color) ? "inset 0 0 0 1px var(--color-fg-muted)" : undefined}} /> : null}</button>}
      </div>)}
      {drag.preview && drag.preview.beforeSheetId === null ? <span aria-hidden data-testid="sheet-tab-drop-indicator" className="w-0.5 shrink-0 bg-accent" /> : null}
    </div>
    <button type="button" aria-label={t("sheet.scrollRight")} title={t("sheet.scrollRight")} disabled={!tabScroll.right} onClick={() => tabScroll.scroll("right")}
      className="flex shrink-0 items-center self-stretch px-1.5 text-fg-muted hover:bg-surface-active disabled:opacity-30"><ChevronRightIcon /></button>
    <span id="sheet-tabs-keyboard-hint" className="sr-only">{t("sheet.keyboardHint")}</span>
    <button type="button" data-testid="workbook-sheet-actions" aria-haspopup="menu" aria-expanded={!!menu} disabled={!!snapshot.editing}
      className="shrink-0 px-3 py-2 text-sm hover:bg-surface-active disabled:opacity-40" onClick={event => {
        const rect = event.currentTarget.getBoundingClientRect(); setAllSheetsOpen(false); setEditingId(undefined);
        setMenu(menu ? undefined : {sheetId: model.activeSheetId, x: rect.left, y: rect.top});
      }}>{t("sheet.actions")}</button>
  </div>
    <WorkbookSheetFeedback session={session} displayLanguage={displayLanguage} />
    {menu ? <WorkbookSheetTabMenu key={menu.sheetId} session={session} target={menu} displayLanguage={displayLanguage}
      onClose={restore => {setMenu(undefined); if (restore) focusTab(menu.sheetId);}} onRename={() => rename(menu.sheetId)} onOutcome={reportOutcome} onError={onError}
      onOpenDialog={(kind, target) => {setMenu(undefined); host.open({id: "sheetDialog", args: {kind, ...target}});}} /> : null}
    {sheetDialog ? <WorkbookSheetDialog key={`${sheetDialog.kind}:${sheetDialog.sheetId}`} session={session} kind={sheetDialog.kind} target={sheetDialog}
      displayLanguage={displayLanguage} onClose={() => host.close("sheetDialog")} onReturnFocus={() => focusTabNow(sheetDialog.sheetId)} onOutcome={reportOutcome} onError={onError} /> : null}
  </>;
}
