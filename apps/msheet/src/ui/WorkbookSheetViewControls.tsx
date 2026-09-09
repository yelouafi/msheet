import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarSheetViewReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const labels = {"freeze-panes": "toolbar.freezePanes", "freeze-top-row": "toolbar.freezeTopRow", "freeze-first-column": "toolbar.freezeFirstColumn", unfreeze: "toolbar.unfreezePanes"} as const;
export function WorkbookSheetViewControls({session, displayLanguage, onOutcome, onError, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void; returnFocusToGrid: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarSheetViewReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const pending = useRef(false), mounted = useRef(true), [busy, setBusy] = useState(false);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  const run = async (command: Parameters<WorkbookSession["execute"]>[0]) => {
    if (pending.current) return;
    pending.current = true; setBusy(true); returnFocusToGrid();
    try {const result = await session.execute(command); if (mounted.current) onOutcome(result);}
    catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>
    <select aria-label={t("toolbar.freezePanesOptions")} className="w-36 rounded border border-gray-200 p-1 text-sm disabled:opacity-40" value="" disabled={!model.freeze.enabled || busy}
      onChange={event => {const option = model.freeze.options.find(option => option.id === event.target.value); if (option?.enabled) void run(option.command);}}>
      <option value="" disabled>{t("toolbar.freezePanesOptions")}</option>
      {model.freeze.options.map(option => <option key={option.id} value={option.id} disabled={!option.enabled}>{t(labels[option.id])}</option>)}
    </select>
    <label className="flex items-center gap-1 px-2 text-sm"><input type="checkbox" checked={model.gridlines.checked} disabled={!model.gridlines.enabled || busy}
      onChange={() => {void run(model.gridlines.command);}} />{t("toolbar.gridlines")}</label>
  </>;
}
