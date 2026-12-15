import {useId, useRef, useState, useSyncExternalStore} from "react";
import {normalizeDocumentColor as normalizeRgb, type ColorTheme, type ColorThemeSlot} from "./spreadsheet-ui-session";
import {createWorkbookColorThemeEditor, getWorkbookColorThemeReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ModalDialog, type ModalDialogHandle} from "./kit/ModalDialog";
import {Button} from "./kit/Button";
import {Select, TextInput} from "./kit/inputs";
import {InlineError} from "./kit/InlineError";
import {useSessionSubmit} from "./kit/use-session-submit";

/** Detached form text and preview. Session owns availability, presets and CAS. */
export function WorkbookColorThemeDialog({session, onClose, returnFocusToGrid, displayLanguage}: {
  session: WorkbookSession; onClose(): void; returnFocusToGrid(): void; displayLanguage?: DisplayLanguageSetting;
}) {
  const {t} = getUiStrings(displayLanguage), title = useId(), dialog = useRef<ModalDialogHandle>(null), presetRef = useRef<HTMLSelectElement>(null);
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookColorThemeReadModel(snapshot);
  const [source] = useState(() => session), [editor] = useState(() => createWorkbookColorThemeEditor(session));
  const current = useRef(session); current.current = session;
  const submission = useSessionSubmit({toError: () => t("colorThemes.rejected")}), {busy, error, setError} = submission;
  const [draft, setDraft] = useState({...editor.palette.colors});
  const normalized = Object.fromEntries(model.slots.map(slot => [slot, normalizeRgb(draft[slot])])) as Record<ColorThemeSlot, string | undefined>;
  const invalid = model.slots.filter(slot => !normalized[slot]);
  const unchanged = !invalid.length && model.slots.every(slot => normalized[slot] === editor.palette.colors[slot]);
  const [preset, setPreset] = useState<string>(() => model.presets.find(item => model.slots.every(slot => editor.palette.colors[slot] === item.palette.colors[slot]))?.id ?? "custom");
  const apply = async () => {
    if (submission.isBusy() || source !== session || invalid.length || unchanged || !model.enabled) return;
    const result = await submission.run(() => editor.apply({colors: normalized} as ColorTheme));
    // A result for a replaced session is not shown here.
    if (!result || source !== current.current) return;
    if (result.status === "rejected") setError(t(result.code === "staleColorTheme" ? "colorThemes.stale"
      : result.code === "worksheetProtected" ? "colorThemes.worksheetProtected" : "colorThemes.rejected"));
    else dialog.current?.close();
  };
  const applyHint = source !== session || !model.enabled ? null
    : invalid.length > 0 ? t("colorThemes.applyInvalid") : unchanged ? t("colorThemes.applyUnchanged") : null;
  // The grid's key, pointer and menu handlers must not see this dialog's events.
  return <div className="contents" onPointerDown={event => event.stopPropagation()} onPointerUp={event => event.stopPropagation()}
    onContextMenu={event => event.stopPropagation()} onKeyDown={event => event.stopPropagation()}>
    <ModalDialog ref={dialog} size="xl" busy={busy} title={t("colorThemes.title")} initialFocusRef={presetRef}
      canClose={() => !submission.isBusy()} onClose={() => {editor.dispose(); onClose();}} onReturnFocus={returnFocusToGrid}
      footer={<>
        {/* Why Apply is unavailable, when the reason is not already shown in the body (availability, a stale session). */}
        {applyHint ? <span id={`${title}-apply-hint`} className="mr-auto self-center text-caption text-fg-muted">{applyHint}</span> : null}
        <Button disabled={busy} onClick={() => dialog.current?.close()}>{t("colorThemes.cancel")}</Button>
        <Button variant="primary" aria-describedby={applyHint ? `${title}-apply-hint` : undefined}
          disabled={busy || source !== session || !model.enabled || invalid.length > 0 || unchanged} onClick={() => void apply()}>{t("colorThemes.apply")}</Button>
      </>}>
      <label className="mt-4 flex items-center gap-3 text-control text-fg-secondary">{t("colorThemes.preset")}
        <Select ref={presetRef} disabled={busy || source !== session} value={preset} onChange={event => {
          setPreset(event.target.value);
          const selected = model.presets.find(item => item.id === event.target.value);
          if (selected) {setDraft({...selected.palette.colors}); setError(undefined);}
        }}>
          {model.presets.map(item => <option key={item.id} value={item.id}>{t(`colorThemes.${item.id}`)}</option>)}
          <option value="custom">{t("colorThemes.custom")}</option>
        </Select>
      </label>
      <p className="mt-3 text-control text-fg-secondary">{t("colorThemes.help")}</p>
      <div className="mt-4 grid grid-cols-2 gap-3 sm:grid-cols-3">
        {model.slots.map(slot => <label key={slot} className="min-w-0 text-control text-fg-secondary">
          <span className="mb-1 block">{t(`colorThemes.${slot}`)}</span>
          <span className="flex items-center gap-2">
            <span aria-hidden="true" className="size-8 shrink-0 rounded-control border border-border-strong" style={{backgroundColor: normalized[slot] ?? "transparent"}} />
            <TextInput value={draft[slot]} disabled={busy || source !== session} spellCheck={false}
              aria-invalid={!normalized[slot]} aria-describedby={!normalized[slot] ? `${title}-${slot}` : undefined}
              className="w-full font-mono" onChange={event => {setPreset("custom"); setDraft({...draft, [slot]: event.target.value}); setError(undefined);}} />
          </span>
          {!normalized[slot] ? <span id={`${title}-${slot}`} className="mt-1 block text-caption text-danger">{t("colorThemes.invalid")}</span> : null}
        </label>)}
      </div>
      {/* A neutral frame (the border token, set inline so no class can recolor it): an accent border would read as focus. */}
      <div className="mt-4 rounded-control border p-3 text-control" aria-label={t("colorThemes.preview")}
        style={{color: normalized.dk1, backgroundColor: normalized.lt1, borderColor: "var(--color-border)"}}>
        <span>{t("colorThemes.preview")}</span>
        <span className="ml-3 inline-block rounded-control px-3 py-1" style={{backgroundColor: normalized.accent1, color: normalized.lt1}}>{t("colorThemes.sample")}</span>
      </div>
      {model.hasActiveColorFilter ? <p role="note" className="mt-3 text-control text-warning">{t("colorThemes.filterWarning")}</p> : null}
      {source !== session ? <InlineError className="mt-3 text-control">{t("colorThemes.stale")}</InlineError>
        : model.disabledReason ? <p role="status" className="mt-3 text-control text-fg-secondary">{t(`colorThemes.${model.disabledReason}`)}</p> : null}
      {error ? <InlineError className="mt-3 text-control">{error}</InlineError> : null}
    </ModalDialog>
  </div>;
}
