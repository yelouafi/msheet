import {useEffect, useId, useRef, useState, useSyncExternalStore} from "react";
import {normalizeDocumentColor as normalizeRgb, type ColorTheme, type ColorThemeSlot} from "./spreadsheet-ui-session";
import {createWorkbookColorThemeEditor, getWorkbookColorThemeReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {useMountedRef} from "./use-mounted-ref";

/** Detached form text and preview. Session owns availability, presets and CAS. */
export function WorkbookColorThemeDialog({session, onClose, returnFocusToGrid, displayLanguage}: {
  session: WorkbookSession; onClose(): void; returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), title = useId(), root = useRef<HTMLDivElement>(null);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookColorThemeReadModel(snapshot);
  const [source] = useState(() => session), [editor] = useState(() => createWorkbookColorThemeEditor(session));
  const current = useRef(session); current.current = session;
  const mounted = useMountedRef(), pending = useRef(false);
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const [draft, setDraft] = useState({...editor.palette.colors});
  const normalized = Object.fromEntries(model.slots.map(slot => [slot, normalizeRgb(draft[slot])])) as Record<ColorThemeSlot, string | undefined>;
  const invalid = model.slots.filter(slot => !normalized[slot]);
  const unchanged = !invalid.length && model.slots.every(slot => normalized[slot] === editor.palette.colors[slot]);
  const [preset, setPreset] = useState<string>(() => model.presets.find(item => model.slots.every(slot => editor.palette.colors[slot] === item.palette.colors[slot]))?.id ?? "custom");
  const alive = () => mounted.current && source === current.current;
  useEffect(() => {root.current?.querySelector("select")?.focus();}, []);
  const close = () => {if (pending.current) return; editor.dispose(); onClose(); returnFocusToGrid();};
  const apply = async () => {
    if (pending.current || source !== session || invalid.length || unchanged || !model.enabled) return;
    pending.current = true; setBusy(true); setError(undefined); root.current?.focus();
    try {
      const result = await editor.apply({colors: normalized} as ColorTheme);
      if (!alive()) return;
      if (result.status === "rejected") setError(t(result.code === "staleColorTheme" ? "colorThemes.stale"
        : result.code === "worksheetProtected" ? "colorThemes.worksheetProtected" : "colorThemes.rejected"));
      else {editor.dispose(); onClose(); returnFocusToGrid();}
    } catch {if (alive()) setError(t("colorThemes.rejected"));}
    finally {pending.current = false; if (alive()) setBusy(false);}
  };
  return <div className="fixed inset-0 z-[80] flex items-center justify-center bg-black/25 p-4"
    onPointerDown={event => event.stopPropagation()} onPointerUp={event => event.stopPropagation()} onContextMenu={event => event.stopPropagation()}>
    <div ref={root} role="dialog" aria-modal="true" aria-labelledby={title} aria-busy={busy} tabIndex={-1}
      className="flex max-h-[calc(100dvh-32px)] w-full max-w-[780px] flex-col rounded-2xl border border-gray-200 bg-white p-5 shadow-xl"
      onKeyDown={event => {
        event.stopPropagation();
        if (event.key === "Escape") {event.preventDefault(); close();}
        if (event.key !== "Tab") return;
        const controls = Array.from(root.current!.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLButtonElement>('button,input,select')).filter(control => !control.disabled);
        const first = controls[0], last = controls.at(-1);
        if (busy || !first) {event.preventDefault(); root.current?.focus();}
        else if (document.activeElement === root.current || event.shiftKey && document.activeElement === first) {event.preventDefault(); (event.shiftKey ? last : first)?.focus();}
        else if (!event.shiftKey && document.activeElement === last) {event.preventDefault(); first.focus();}
      }}>
      <h2 id={title} className="text-lg font-semibold">{t("colorThemes.title")}</h2>
      <div className="min-h-0 overflow-y-auto pr-1">
        <label className="mt-4 flex items-center gap-3 text-sm">{t("colorThemes.preset")}
          <select disabled={busy || source !== session} className="rounded border px-3 py-2" value={preset} onChange={event => {
            setPreset(event.target.value);
            const selected = model.presets.find(item => item.id === event.target.value);
            if (selected) {setDraft({...selected.palette.colors}); setError(undefined);}
          }}>
            {model.presets.map(item => <option key={item.id} value={item.id}>{t(`colorThemes.${item.id}`)}</option>)}
            <option value="custom">{t("colorThemes.custom")}</option>
          </select>
        </label>
        <p className="mt-3 text-sm text-gray-600">{t("colorThemes.help")}</p>
        <div className="mt-4 grid grid-cols-2 gap-3 sm:grid-cols-3">
          {model.slots.map(slot => <label key={slot} className="min-w-0 text-sm">
            <span className="mb-1 block">{t(`colorThemes.${slot}`)}</span>
            <span className="flex items-center gap-2">
              <span aria-hidden="true" className="h-8 w-8 shrink-0 rounded border" style={{backgroundColor: normalized[slot] ?? "transparent"}} />
              <input type="text" value={draft[slot]} disabled={busy || source !== session} spellCheck={false}
                aria-invalid={!normalized[slot]} aria-describedby={!normalized[slot] ? `${title}-${slot}` : undefined}
                className="min-w-0 w-full rounded border px-2 py-1.5 font-mono" onChange={event => {setPreset("custom"); setDraft({...draft, [slot]: event.target.value}); setError(undefined);}} />
            </span>
            {!normalized[slot] ? <span id={`${title}-${slot}`} className="mt-1 block text-xs text-red-700">{t("colorThemes.invalid")}</span> : null}
          </label>)}
        </div>
        <div className="mt-4 rounded border-2 p-3 text-sm" aria-label={t("colorThemes.preview")}
          style={{color: normalized.dk1, backgroundColor: normalized.lt1, borderColor: normalized.accent1}}>
          <span>{t("colorThemes.preview")}</span>
          <span className="ml-3 inline-block rounded px-3 py-1" style={{backgroundColor: normalized.accent1, color: normalized.lt1}}>{t("colorThemes.sample")}</span>
        </div>
        {model.hasActiveColorFilter ? <p role="note" className="mt-3 text-sm text-amber-800">{t("colorThemes.filterWarning")}</p> : null}
        {source !== session ? <p role="alert" className="mt-3 text-sm text-red-700">{t("colorThemes.stale")}</p>
          : model.disabledReason ? <p role="status" className="mt-3 text-sm text-gray-700">{t(`colorThemes.${model.disabledReason}`)}</p> : null}
        {error ? <p role="alert" className="mt-3 text-sm text-red-700">{error}</p> : null}
      </div>
      <div className="mt-5 flex shrink-0 justify-end gap-2">
        <button type="button" disabled={busy} onClick={close} className="rounded bg-gray-100 px-4 py-2 text-sm">{t("colorThemes.cancel")}</button>
        <button type="button" disabled={busy || source !== session || !model.enabled || invalid.length > 0 || unchanged} onClick={() => void apply()}
          className="rounded bg-green-700 px-4 py-2 text-sm text-white disabled:bg-gray-300">{t("colorThemes.apply")}</button>
      </div>
    </div>
  </div>;
}
