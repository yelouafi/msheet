import {useMountedRef} from "./use-mounted-ref";
import {ToolbarFloatingContent} from "./WorkbookToolbar";
import {useRef, useState, useSyncExternalStore} from "react";
import {getWorkbookPasteSpecialReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings, type UiMessageKey} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useModalFocus} from "./use-modal-focus";
type Options = Parameters<WorkbookSession["pasteSpecial"]>[0];
type Props = {session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void;
  onError: (error: unknown) => void; returnFocusToGrid: () => void};
const modeLabels = {values: "toolbar.pasteSpecial.values", formula: "toolbar.pasteSpecial.formulas", formats: "toolbar.pasteSpecial.formats",
  validation: "toolbar.pasteSpecial.validation", "column-width": "toolbar.pasteSpecial.columnWidths"} as const satisfies Record<Options["mode"], UiMessageKey>;

export function WorkbookPasteSpecialControls(props: Props) {
  const snapshot = useSyncExternalStore(props.session.subscribe, props.session.snapshot), model = getWorkbookPasteSpecialReadModel(snapshot);
  const [open, setOpen] = useState(false), {t} = getUiStrings(props.displayLanguage);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const pending = useRef(false), mounted = useMountedRef();
  const quickPaste = async (mode: string) => {
    const option = model.pasteTypeOptions.find(option => option.mode === mode);
    if (!option?.enabled || pending.current || open) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await props.session.execute(option.command);
      if (!mounted.current) return;
      props.onOutcome(result);
      if (result.status === "rejected") setError(result.message);
      else props.returnFocusToGrid();
    } catch (failure) {if (mounted.current) {setError(String(failure)); props.onError(failure);}}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <>
    <select data-testid="workbook-paste-special-quick" aria-label={t("toolbar.pasteSpecialOptions")} value="" disabled={!model.enabled || busy || open}
      className="w-36 rounded border border-gray-200 p-1 text-sm disabled:opacity-40" onChange={event => {void quickPaste(event.target.value);}}>
      <option value="" disabled>{t("toolbar.pasteSpecial")}</option>
      {model.pasteTypeOptions.map(option => <option key={option.mode} value={option.mode} disabled={!option.enabled}>{t(modeLabels[option.mode])}</option>)}
    </select>
    <button type="button" data-testid="workbook-paste-special-open" disabled={!model.enabled || busy}
      className="rounded px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" onClick={() => {setError(undefined); setOpen(true);}}>{t("pasteSpecial.title")}</button>
    {error ? <span role="alert" className="text-sm text-red-700">{error}</span> : null}
    {open ? <ToolbarFloatingContent><WorkbookPasteSpecialDialog {...props} onClose={() => setOpen(false)} /></ToolbarFloatingContent> : null}
  </>;
}
export function WorkbookPasteSpecialDialog({session, displayLanguage, onOutcome, onError, returnFocusToGrid, onClose}: Props & {onClose: () => void}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot);
  const [draft, setDraft] = useState<Options>({mode: "values", operation: "none", transpose: false, skipBlanks: false});
  const model = getWorkbookPasteSpecialReadModel(snapshot, draft), {t} = getUiStrings(displayLanguage);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const root = useRef<HTMLFormElement>(null), first = useRef<HTMLInputElement>(null), pending = useRef(false), mounted = useMountedRef(), closed = useRef(false);
  const {closeAndRestoreFocus} = useModalFocus({containerRef: root, initialFocusRef: first,
    onClose: () => {if (!pending.current) {closed.current = true; onClose();}}, onReturnFocus: () => {if (closed.current) returnFocusToGrid();}});
  const update = (patch: Partial<Options>) => {setDraft({...model.options, ...patch}); setError(undefined);};
  const submit = async () => {
    if (pending.current || !model.enabled) return;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.execute(model.command);
      if (!mounted.current) return;
      onOutcome(result);
      if (result.status === "rejected") setError(result.message);
      else {pending.current = false; closeAndRestoreFocus();}
    } catch (failure) {if (mounted.current) {setError(String(failure)); onError(failure);}}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[120] flex items-center justify-center bg-black/25 p-4">
    <form ref={root} data-testid="workbook-paste-special-dialog" role="dialog" aria-modal="true" aria-label={t("pasteSpecial.title")}
      className="w-full max-w-[430px] rounded-xl border border-gray-200 bg-white p-4 shadow-xl" onSubmit={event => {event.preventDefault(); void submit();}}>
      <h2 className="text-lg font-semibold">{t("pasteSpecial.title")}</h2>
      {model.rangeSummary ? <p className="mt-1 text-xs text-gray-500">{t("pasteSpecial.rangeSummary", model.rangeSummary)}</p> : null}
      <div className="mt-4 grid grid-cols-2 gap-4">
        <fieldset disabled={busy} className="rounded-lg border border-gray-200 p-2">
          <legend className="px-1 text-sm">{t("pasteSpecial.pasteType")}</legend>
          {model.pasteTypeOptions.map((option, index) => <label key={option.mode} className="flex min-h-9 items-center gap-2 text-sm">
            <input ref={index === 0 ? first : undefined} type="radio" name="workbook-paste-mode" data-testid={`workbook-paste-mode-${option.mode}`}
              checked={model.options.mode === option.mode} disabled={!option.enabled} onChange={() => update({mode: option.mode})} />{t(modeLabels[option.mode])}
          </label>)}
        </fieldset>
        <fieldset disabled={busy} className="rounded-lg border border-gray-200 p-2">
          <legend className="px-1 text-sm">{t("pasteSpecial.operation")}</legend>
          {model.operationOptions.map(option => <label key={option.operation} className="flex min-h-9 items-center gap-2 text-sm">
            <input type="radio" name="workbook-paste-operation" data-testid={`workbook-paste-operation-${option.operation}`}
              checked={model.options.operation === option.operation} disabled={!option.enabled} onChange={() => update({operation: option.operation})} />{t(`pasteSpecial.operation.${option.operation}`)}
          </label>)}
        </fieldset>
      </div>
      <div className="mt-4 flex gap-4 text-sm">
        <label><input type="checkbox" className="mr-2" data-testid="workbook-paste-skip-blanks" checked={model.options.skipBlanks}
          disabled={busy || !model.skipBlanksEnabled} onChange={event => update({skipBlanks: event.target.checked})} />{t("pasteSpecial.skipBlanks")}</label>
        <label><input type="checkbox" className="mr-2" data-testid="workbook-paste-transpose" checked={model.options.transpose}
          disabled={busy || !model.transposeEnabled} onChange={event => update({transpose: event.target.checked})} />{t("pasteSpecial.transpose")}</label>
      </div>
      {error ? <p role="alert" className="mt-3 text-sm text-red-700">{error}</p> : null}
      <div className="mt-4 flex justify-end gap-2">
        <button type="button" disabled={busy} className="rounded bg-gray-100 px-3 py-2 text-sm" onClick={closeAndRestoreFocus}>{t("pasteSpecial.cancel")}</button>
        <button type="submit" data-testid="workbook-paste-special-apply" disabled={busy || !model.enabled}
          className="rounded bg-green-700 px-3 py-2 text-sm text-white disabled:opacity-40">{t("pasteSpecial.apply")}</button>
      </div>
    </form>
  </div>;
}
