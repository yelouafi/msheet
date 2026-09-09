import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookSheetTabsReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {WorkbookSheetControls} from "./WorkbookSheetControls";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookSheetTabs({session, displayLanguage, onOutcome, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (outcome: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const model = getWorkbookSheetTabsReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const tabs = useRef<HTMLDivElement>(null), pending = useRef(false), mounted = useRef(true);
  const [busy, setBusy] = useState(false);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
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
  return <div className="flex shrink-0 items-center border-t border-gray-300 bg-gray-50" data-testid="workbook-sheet-tabs">
    <button type="button" className="shrink-0 px-3 py-2 text-lg hover:bg-gray-200 disabled:opacity-40" aria-label={t("sheet.add")}
      disabled={busy || !!snapshot.editing} onClick={() => {void add();}}>+</button>
    <div ref={tabs} role="tablist" aria-label={t("sheet.tabs")} className="flex min-w-0 flex-1 overflow-x-auto"
      onKeyDown={event => {
        const controls = Array.from(tabs.current?.querySelectorAll<HTMLButtonElement>('[role="tab"]') ?? []);
        const index = controls.indexOf(event.target as HTMLButtonElement);
        if (index < 0) return;
        const target = event.key === "Home" ? 0 : event.key === "End" ? controls.length - 1
          : event.key === "ArrowLeft" ? (index + controls.length - 1) % controls.length
          : event.key === "ArrowRight" ? (index + 1) % controls.length : -1;
        if (target < 0) return;
        event.preventDefault(); controls[target].focus(); controls[target].click();
      }}>
      {model.sheetTabs.map(sheet => <button key={sheet.id} role="tab" type="button" aria-selected={sheet.id === model.activeSheetId}
        tabIndex={sheet.id === model.activeSheetId ? 0 : -1} data-sheet-id={sheet.id}
        className={`shrink-0 border-r border-gray-200 px-4 py-2 text-sm ${sheet.id === model.activeSheetId ? "bg-white font-semibold text-blue-700" : "hover:bg-gray-200"}`}
        style={sheet.color ? {boxShadow: `inset 0 -3px ${sheet.color}`} : undefined}
        onClick={() => activate(sheet.id)}>{sheet.name}</button>)}
    </div>
    <WorkbookSheetControls session={session} displayLanguage={displayLanguage} onOutcome={onOutcome} onError={onError} />
  </div>;
}
