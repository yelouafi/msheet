import {useEffect, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookSheetManagementReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {WorkbookMoveCopySheetDialog} from "./WorkbookMoveCopySheetDialog";
import {WorkbookDeleteSheetDialog} from "./WorkbookDeleteSheetDialog";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export function WorkbookSheetControls({session, displayLanguage, onOutcome, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (outcome: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookSheetManagementReadModel(snapshot);
  const {t} = getUiStrings(displayLanguage), root = useRef<HTMLDetailsElement>(null);
  const [name, setName] = useState(model?.name ?? ""), [busy, setBusy] = useState(false);
  const [color, setColor] = useState(model?.color ?? "");
  const [moveTarget, setMoveTarget] = useState<string | null>(null);
  const [deleteTarget, setDeleteTarget] = useState<{sheetId: string; name: string} | null>(null);
  const pending = useRef(false), mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false;};}, []);
  useEffect(() => {setName(model?.name ?? "");}, [model?.sheetId, model?.name]);
  useEffect(() => {setColor(model?.color ?? "");}, [model?.sheetId, model?.color]);
  if (!model) return null;
  const run = async (command: Parameters<WorkbookSession["execute"]>[0]) => {
    if (pending.current) return;
    pending.current = true; setBusy(true);
    try {
      const outcome = await session.execute(command);
      if (mounted.current) {
        onOutcome(outcome);
        if (outcome.status !== "rejected" && root.current) {
          const restore = root.current.contains(document.activeElement);
          root.current.open = false;
          if (restore) root.current.querySelector("summary")?.focus();
        }
      }
    } catch (error) {if (mounted.current) onError(error);}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  const buttonClass = "rounded border border-gray-200 px-2 py-1 text-left text-sm hover:bg-gray-100 disabled:opacity-40";
  return <><details ref={root} className="relative shrink-0" onKeyDown={event => {
    if (event.key === "Escape") {event.preventDefault(); if (root.current) {root.current.open = false; root.current.querySelector("summary")?.focus();}}
  }}>
    <summary className="cursor-pointer px-3 py-2 text-sm">{t("sheet.actions")}</summary>
    <div className="absolute bottom-full right-0 z-50 mb-1 max-h-[65vh] w-64 max-w-[90vw] overflow-auto rounded-lg border border-gray-200 bg-white p-3 shadow-lg">
      <fieldset disabled={busy || !model.enabled} className="flex flex-col gap-2">
        <form className="flex flex-col gap-1" onSubmit={event => {event.preventDefault(); void run({...model.renameCommand, name});}}>
          <label className="text-sm">{t("sheet.rename")}<input aria-label={t("sheet.rename")} className="mt-1 w-full rounded border border-gray-300 px-2 py-1"
            value={name} onChange={event => setName(event.target.value)} /></label>
          <button type="submit" className={buttonClass}>{t("sheet.rename")}</button>
        </form>
        <button type="button" className={buttonClass} onClick={() => {void run(model.duplicateCommand);}}>{t("sheet.duplicate")}</button>
        <button type="button" className={buttonClass} onClick={() => setMoveTarget(model.sheetId)}>{t("sheet.moveOrCopy")}</button>
        <button type="button" className={buttonClass} disabled={!model.moveLeftCommand} onClick={() => {if (model.moveLeftCommand) void run(model.moveLeftCommand);}}>{t("sheet.moveLeft")}</button>
        <button type="button" className={buttonClass} disabled={!model.moveRightCommand} onClick={() => {if (model.moveRightCommand) void run(model.moveRightCommand);}}>{t("sheet.moveRight")}</button>
        <button type="button" className={buttonClass} disabled={!model.hideCommand} onClick={() => {if (model.hideCommand) void run(model.hideCommand);}}>{t("sheet.hide")}</button>
        <form className="flex flex-col gap-1" onSubmit={event => {event.preventDefault(); void run({...model.colorCommand, color: color || null});}}>
          <label className="text-sm">{t("sheet.tabColorCustom")}<input aria-label={t("sheet.tabColorCustom")} value={color}
            className="mt-1 w-full rounded border border-gray-300 px-2 py-1" onChange={event => setColor(event.target.value)} /></label>
          <button type="submit" className={buttonClass}>{t("sheet.tabColorApply")}</button>
          <button type="button" className={buttonClass} onClick={() => {void run({...model.colorCommand, color: null});}}>{t("sheet.tabColorNone")}</button>
        </form>
        <button type="button" className={buttonClass} disabled={!model.deleteCommand} onClick={() => setDeleteTarget({sheetId: model.sheetId, name: model.name})}>{t("sheet.delete")}</button>
        {model.hiddenSheets.length ? <label className="text-sm">{t("sheet.unhideSelection")}
          <select aria-label={t("sheet.unhideSelection")} className="mt-1 w-full rounded border border-gray-300 px-2 py-1" value=""
            onChange={event => {const sheet = model.hiddenSheets.find(sheet => sheet.id === event.target.value); if (sheet) void run(sheet.command);}}>
            <option value="" disabled>{t("sheet.unhideMenu")}</option>
            {model.hiddenSheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
          </select>
        </label> : null}
      </fieldset>
    </div>
  </details>
    {moveTarget ? <WorkbookMoveCopySheetDialog session={session} sheetId={moveTarget} displayLanguage={displayLanguage}
      onClose={() => setMoveTarget(null)} onOutcome={onOutcome} onError={onError} /> : null}
    {deleteTarget ? <WorkbookDeleteSheetDialog session={session} target={deleteTarget} displayLanguage={displayLanguage}
      onClose={() => setDeleteTarget(null)} onOutcome={onOutcome} onError={onError} /> : null}
  </>;
}
