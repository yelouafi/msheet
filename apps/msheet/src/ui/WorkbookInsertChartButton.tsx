import {useEffect, useRef, useState} from "react";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import {createWorkbookChartInsertionViewModel} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";

type Outcome = (outcome: Awaited<ReturnType<WorkbookSession["execute"]>>) => void;

/** Inserts a chart from the selection (or a PivotTable): one insertion at a time, ignored after a session or pivot switch. */
export function useWorkbookChartInsertion({session, snapshot, pivotId, onOutcome, onError}: {
  session: WorkbookSession; snapshot: WorkbookSessionSnapshot; pivotId?: string; onOutcome: Outcome; onError: (error: unknown) => void;
}) {
  const model = createWorkbookChartInsertionViewModel(snapshot, pivotId);
  const [pending, setPending] = useState(false), busy = useRef(false), lifetime = useRef(0);
  useEffect(() => {lifetime.current++; busy.current = false; setPending(false); return () => {lifetime.current++;};}, [session, pivotId]);
  const insert = async () => {
    if (busy.current || !model.command) return;
    const epoch = lifetime.current; busy.current = true; setPending(true);
    try {const result = await session.execute(model.command); if (epoch === lifetime.current) onOutcome(result);}
    catch (error) {if (epoch === lifetime.current) onError(error);}
    finally {if (epoch === lifetime.current) {busy.current = false; setPending(false);}}
  };
  return {enabled: model.enabled && !pending, readError: model.readError, run: () => {void insert();}};
}

export function WorkbookInsertChartButton({session, snapshot, pivotId, displayLanguage, onOutcome, onError}: {
  session: WorkbookSession; snapshot: WorkbookSessionSnapshot; pivotId?: string; displayLanguage?: DisplayLanguageSetting;
  onOutcome: Outcome; onError: (error: unknown) => void;
}) {
  const chart = useWorkbookChartInsertion({session, snapshot, pivotId, onOutcome, onError}), {t} = getUiStrings(displayLanguage);
  return <button type="button" disabled={!chart.enabled} title={chart.readError ?? undefined}
    className="rounded px-3 py-1 text-sm hover:bg-surface-hover disabled:opacity-40" onClick={chart.run}>{t(pivotId ? "pivotChart.insert" : "toolbar.insertChart")}</button>;
}
