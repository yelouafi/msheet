import {useEffect, useMemo, useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookSlicerEditorReadModel, type WorkbookSession, type WorkbookSlicerEditorCommand} from "./spreadsheet-ui-session";
import {InspectorPanelHeaderView} from "./InspectorPrimitivesView";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookSlicerEditorPanel({session, objectId, displayLanguage, onClose, onCollapse = onClose}: {
  session: WorkbookSession; objectId: string; displayLanguage?: DisplayLanguageSetting; onClose(): void; onCollapse?(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), {t} = getUiStrings(displayLanguage);
  const owner = useMemo(() => ({session, objectId}), [session, objectId]), active = useRef<typeof owner | null>(owner); active.current = owner;
  const busy = useRef<typeof owner | null>(null), close = useRef(onClose); close.current = onClose;
  const [pending, setPending] = useState<typeof owner | null>(null), [failure, setFailure] = useState<{owner: typeof owner; message: string}>();
  const [draft, setDraft] = useState<{owner: typeof owner; target: NonNullable<ReturnType<typeof getWorkbookSlicerEditorReadModel>>["target"]; value: string}>();
  useEffect(() => {active.current = owner; return () => {if (active.current === owner) active.current = null;};}, [owner]);
  let model: ReturnType<typeof getWorkbookSlicerEditorReadModel> = null, readError: string | null = null;
  try {model = getWorkbookSlicerEditorReadModel(snapshot, objectId);} catch (error) {readError = error instanceof Error ? error.message : String(error);}
  const unavailable = !readError && (!model || model.sheetId !== snapshot.activeSheetId);
  useEffect(() => {if (unavailable) close.current();}, [owner, unavailable]);
  const run = async (command: WorkbookSlicerEditorCommand | null) => {
    if (!command || busy.current === owner || active.current !== owner) return;
    busy.current = owner; setPending(owner); setFailure(undefined);
    try {
      const result = await session.execute(command);
      if (active.current !== owner) return;
      if (result.status === "rejected" && result.code !== "canceled") setFailure({owner, message: result.message});
      else {setDraft(undefined); if (command.edit.kind === "delete") close.current();}
    } catch (error) {if (active.current === owner) setFailure({owner, message: error instanceof Error ? error.message : String(error)});}
    finally {if (active.current === owner) {busy.current = null; setPending(null);}}
  };
  if (unavailable) return null;
  const current = draft?.owner === owner ? draft : {owner, target: model?.target ?? null, value: model?.name ?? ""};
  return <section className="flex h-full min-h-0 flex-col bg-white" data-testid="workbook-slicer-editor">
    <InspectorPanelHeaderView title={t("slicer.reportConnections")} subtitle={model?.name} displayLanguage={displayLanguage} onClose={onClose} onCollapse={onCollapse} />
    {readError || failure?.owner === owner ? <p role="alert" className="p-3 text-xs text-red-700">{readError ?? failure?.message}</p> : null}
    {model ? <fieldset disabled={!model.enabled || pending === owner} className="flex flex-col gap-3 overflow-y-auto p-3 text-xs">
      <form className="flex gap-2" onSubmit={event => {event.preventDefault(); if (current.target) void run({...current.target, edit: {kind: "rename", name: current.value}});}}>
        <input data-testid="workbook-slicer-name" className="min-w-0 flex-1 rounded border border-gray-300 px-2 py-1" value={current.value}
          aria-label={t("workbook.rename", {name: model.name})} onChange={event => setDraft({...current, value: event.target.value})} />
        <button type="submit" className="rounded border border-gray-300 px-2 py-1">{t("pivotTable.apply")}</button>
      </form>
      {draft?.owner === owner ? <button type="button" className="self-start rounded border border-gray-300 px-2 py-1" onClick={() => setDraft(undefined)}>{t("pivotTable.cancel")}</button> : null}
      <div className="flex flex-col gap-2">{model.connections.map(connection => <label key={connection.id} className="flex items-center gap-2">
        <input type="checkbox" checked={connection.connected} disabled={!connection.command} data-testid={`workbook-slicer-connection-${connection.id}`}
          onChange={() => {void run(connection.command);}} />{connection.name} <span className="text-gray-500">({connection.sheetName})</span>
      </label>)}</div>
      <button type="button" disabled={!model.deleteCommand} className="self-start rounded border border-gray-300 px-2 py-1"
        onClick={() => {void run(model!.deleteCommand);}}>{t("menu.delete")}</button>
    </fieldset> : null}
  </section>;
}
