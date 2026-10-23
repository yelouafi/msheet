import {useEffect, useRef, useState} from "react";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import {createWorkbookSlicerInsertionViewModel} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
export function WorkbookInsertSlicerControls({session, snapshot, pivotId, displayLanguage}: {
  session: WorkbookSession; snapshot: WorkbookSessionSnapshot; pivotId: string; displayLanguage?: DisplayLanguageSetting;
}) {
  const [expanded, setExpanded] = useState(false), [pending, setPending] = useState(false), [failure, setFailure] = useState<string | null>(null);
  const busy = useRef(false), lifetime = useRef(0), {t} = getUiStrings(displayLanguage);
  useEffect(() => {lifetime.current++; busy.current = false; setPending(false); setFailure(null);
    return () => {lifetime.current++;};}, [session, pivotId]);
  const model = expanded ? createWorkbookSlicerInsertionViewModel(snapshot, pivotId) : null;
  const insert = async (command: NonNullable<NonNullable<typeof model>["fields"][number]["command"]>) => {
    if (busy.current) return;
    const epoch = lifetime.current; busy.current = true; setPending(true); setFailure(null);
    try {
      const result = await session.execute(command);
      if (epoch === lifetime.current && result.status === "rejected") setFailure(result.message);
    } catch (error) {if (epoch === lifetime.current) setFailure(error instanceof Error ? error.message : String(error));}
    finally {if (epoch === lifetime.current) {busy.current = false; setPending(false);}}
  };
  return <details data-testid="workbook-insert-slicer" onToggle={event => setExpanded(event.currentTarget.open)}>
    <summary className="cursor-pointer text-xs font-semibold">{t("slicer.insert")}</summary>
    {model ? <div className="mt-2 flex flex-col gap-1">
      {failure || model.readError ? <p role="alert" className="text-xs text-danger">{failure ?? model.readError}</p> : null}
      {model.fields.map(field => <div key={field.id} className="flex flex-col gap-1"><button type="button" disabled={pending || !field.command}
        data-testid={`workbook-insert-slicer-${field.id}`} className="rounded border border-border-strong px-2 py-1 text-left text-xs disabled:opacity-40"
        onClick={() => {if (field.command) void insert(field.command);}}>{t("slicer.insertFor", {name: field.name})}</button>
        {field.timelineCommand ? <button type="button" disabled={pending} data-testid={`workbook-insert-timeline-${field.id}`} className="rounded border border-border-strong px-2 py-1 text-left text-xs disabled:opacity-40" onClick={() => {if (field.timelineCommand) void insert(field.timelineCommand);}}>{t("timeline.insertFor", {name: field.name})}</button> : null}
      </div>)}
    </div> : null}
  </details>;
}
