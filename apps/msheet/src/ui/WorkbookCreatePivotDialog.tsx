import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useRef, useState} from "react";
import {createWorkbookPivotInsertion, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
export function WorkbookCreatePivotDialog({session, ...props}: {session: WorkbookSession; onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const [binding, setBinding] = useState<{session: WorkbookSession; insertion: ReturnType<typeof createWorkbookPivotInsertion>}>();
  useEffect(() => {const insertion = createWorkbookPivotInsertion(session); setBinding({session, insertion}); return () => insertion.dispose();}, [session]);
  return binding?.session === session ? <Content insertion={binding.insertion} {...props} /> : null;
}
function Content({insertion, onClose, returnFocusToGrid, displayLanguage}: {insertion: ReturnType<typeof createWorkbookPivotInsertion>;
  onClose: () => void; returnFocusToGrid: () => void; displayLanguage?: DisplayLanguageSetting}) {
  const {t} = getUiStrings(displayLanguage), model = insertion.read();
  const [mode, setMode] = useState<"newSheet" | "existingSheet">("newSheet"), [anchor, setAnchor] = useState("A1");
  const [sheetId, setSheetId] = useState(model.enabled ? model.sourceSheetId : "");
  const [automatic, setAutomatic] = useState(false), [pending, setPending] = useState(false), [error, setError] = useState<string>();
  const active = useMountedRef(), busy = useRef(false), form = useRef<HTMLFormElement>(null);
  const close = () => {if (busy.current) return; onClose(); returnFocusToGrid();};
  useEffect(() => {form.current?.querySelector<HTMLButtonElement>('button[type="submit"]')?.focus();}, []);
  const submit = async () => {
    if (!model.enabled || busy.current) return;
    busy.current = true; setPending(true); setError(undefined);
    try {
      const result = await insertion.submit({name: model.name, initialFieldPlacement: automatic ? "automatic" : "empty",
        destination: mode === "newSheet" ? {kind: "newSheet", name: model.newSheetName} : {kind: "existingSheet", sheetId, anchor}});
      if (!active.current) return;
      if (result.status === "committed") {onClose(); returnFocusToGrid();}
      else if (result.status !== "rejected" || result.code !== "canceled") setError(t(result.status === "rejected" && result.code === "staleRevision" ? "pivotTable.error.staleSource" : result.status === "rejected" && result.code === "invalidPivotDestination" ? "pivotTable.error.invalidDestination" : "pivotTable.error.creationFailed"));
    } catch {if (active.current) setError(t("pivotTable.error.creationFailed"));}
    finally {if (active.current) {busy.current = false; setPending(false);}}
  };
  return <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/25 p-4" onMouseDown={event => {if (event.target === event.currentTarget) close();}}>
    <form ref={form} role="dialog" aria-modal="true" aria-label={t("pivotTable.dialogLabel")} className="w-full max-w-[460px] rounded-2xl border border-gray-200 bg-white p-5 shadow-xl"
      onSubmit={event => {event.preventDefault(); void submit();}} onKeyDown={event => {
        if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); close();}
        if (event.key === "Tab") {
          const controls = Array.from(form.current?.querySelectorAll<HTMLElement>('button:not(:disabled), input:not(:disabled), select:not(:disabled)') ?? []);
          const next = event.shiftKey ? controls[controls.length - 1] : controls[0];
          if (document.activeElement === (event.shiftKey ? controls[0] : controls[controls.length - 1])) {event.preventDefault(); next?.focus();}
        }
      }}>
      <h2 className="text-lg font-semibold">{t("pivotTable.title")}</h2>
      <p className="mt-1 text-xs text-gray-500">{t("pivotTable.description")}</p>
      <p className="my-3 rounded border border-gray-200 bg-gray-50 p-2 text-sm" data-testid="workbook-pivot-insert-source">{model.enabled ? model.sourceLabel : t("pivotTable.sourceUnavailable")}</p>
      <fieldset disabled={pending || !model.enabled} className="flex flex-col gap-3 text-sm">
        <label className="flex flex-col gap-1">{t("pivotTable.destination")}
          <select className="rounded border border-gray-300 p-2" value={mode} onChange={event => setMode(event.target.value as typeof mode)}>
            <option value="newSheet">{t("pivotTable.newWorksheet")}</option><option value="existingSheet">{t("pivotTable.existingWorksheet")}</option>
          </select>
        </label>
        {mode === "existingSheet" && model.enabled ? <>
          <label className="flex flex-col gap-1">{t("pivotTable.worksheet")}
            <select className="rounded border border-gray-300 p-2" value={sheetId} onChange={event => setSheetId(event.target.value)}>
              {model.destinations.map(sheet => <option key={sheet.id} value={sheet.id} disabled={!sheet.enabled}>{sheet.name}</option>)}
            </select>
          </label>
          <label className="flex flex-col gap-1">{t("pivotTable.location")}<input className="rounded border border-gray-300 p-2" value={anchor} onChange={event => setAnchor(event.target.value)} /></label>
        </> : null}
        <label className="flex items-center gap-2"><input type="checkbox" checked={automatic} onChange={event => setAutomatic(event.target.checked)} />{t("pivotTable.automaticFields")}</label>
      </fieldset>
      {error || !model.enabled ? <p role="alert" className="mt-3 text-sm text-red-700">{error ?? t("pivotTable.error.invalidSource")}</p> : null}
      <div className="mt-5 flex justify-end gap-2">
        <button type="button" disabled={pending} onClick={close} className="rounded bg-gray-100 px-4 py-2 text-sm disabled:opacity-40">{t("pivotTable.cancel")}</button>
        <button type="submit" disabled={pending || !model.enabled} className="rounded bg-green-700 px-4 py-2 text-sm text-white disabled:opacity-40">{t("pivotTable.create")}</button>
      </div>
    </form>
  </div>;
}
