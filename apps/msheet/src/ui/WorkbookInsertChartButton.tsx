import {useEffect, useRef, useState, type Ref} from "react";
import type {WorkbookSession, WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import {createWorkbookChartInsertionViewModel} from "./spreadsheet-ui-renderer";
import type {DisplayLanguageSetting} from "./display-language";
import {getUiStrings} from "./ui-messages";
export function WorkbookInsertChartButton({session, snapshot, pivotId, displayLanguage, onOutcome, onError, buttonRef}: {
  buttonRef?: Ref<HTMLButtonElement>;
  session: WorkbookSession; snapshot: WorkbookSessionSnapshot; pivotId?: string; displayLanguage?: DisplayLanguageSetting;
  onOutcome: (outcome: Awaited<ReturnType<WorkbookSession["execute"]>>) => void; onError: (error: unknown) => void;
}) {
  const model = createWorkbookChartInsertionViewModel(snapshot, pivotId), {t} = getUiStrings(displayLanguage);
  const [pending, setPending] = useState(false), busy = useRef(false), lifetime = useRef(0);
  useEffect(() => {lifetime.current++; busy.current = false; setPending(false); return () => {lifetime.current++;};}, [session, pivotId]);
  const insert = async () => {
    if (busy.current || !model.command) return;
    const epoch = lifetime.current; busy.current = true; setPending(true);
    try {const result = await session.execute(model.command); if (epoch === lifetime.current) onOutcome(result);}
    catch (error) {if (epoch === lifetime.current) onError(error);}
    finally {if (epoch === lifetime.current) {busy.current = false; setPending(false);}}
  };
  return <button ref={buttonRef} type="button" disabled={!model.enabled || pending} title={model.readError ?? undefined}
    className="rounded px-3 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => {void insert();}}>{t(pivotId ? "pivotChart.insert" : "toolbar.insertChart")}</button>;
}
