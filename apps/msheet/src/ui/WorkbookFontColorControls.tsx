import {ColorPickerButton} from "./ColorPickerButton";
import {TextColorIcon, FillColorIcon} from "./icons";
import {DialogPopover, ToolbarPopover} from "./ToolbarPopover";
import {InlineError} from "./kit/InlineError";
import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useId, useRef, useState, useSyncExternalStore, type ReactNode, type RefObject} from "react";
import {FONT_FAMILY_OPTIONS} from "./font-family-options";
import {getWorkbookToolbarFormattingReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {cellColorPickerTheme} from "./color-picker-theme";

const fields = [["fontFamily", "toolbar.fontFamily.label"], ["fontSize", "toolbar.fontSize.label"], ["textColor", "toolbar.textColor"], ["bgColor", "toolbar.backgroundColor"]] as const;

function FieldForm({label, value, disabled, applyLabel, onSubmit, children, list}: {
  label: string; value: string; disabled: boolean; applyLabel: string; /** Resolves whether the value applied; a rejected draft keeps its field focused for correction. */
  onSubmit: (value: string) => Promise<boolean>; children?: ReactNode; list?: string;
}) {
  const [draft, setDraft] = useState(value), input = useRef<HTMLInputElement>(null);
  // Bumped on a rejected submit: focus returns to the field once it is enabled again (it is disabled while busy).
  const [rejected, setRejected] = useState(0);
  useEffect(() => {setDraft(value);}, [value]);
  useEffect(() => {if (rejected) input.current?.focus();}, [rejected]);
  return <form className="grid grid-cols-[minmax(0,1fr)_auto] items-end gap-2" onSubmit={event => {
    event.preventDefault();
    if (!disabled) void onSubmit(draft).then(applied => {if (!applied) setRejected(count => count + 1);});
  }}>
    <label className="text-sm">{label}<input ref={input} aria-label={label} disabled={disabled} value={draft} list={list}
      className="mt-1 w-full rounded border border-gray-300 p-1" onChange={event => setDraft(event.target.value)} /></label>
    <button type="submit" aria-label={`${applyLabel}: ${label}`} disabled={disabled} className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40">{applyLabel}</button>
    {children}
  </form>;
}

type FormatSubmit = (command: Parameters<WorkbookSession["execute"]>[0], propagateRejection?: boolean) => Promise<boolean>;

/** One format command at a time; a rejection shows its message. `propagateRejection` lets a color picker keep its draft. */
function useFormatSubmit(session: WorkbookSession, enabled: boolean, onOutcome: (result: WorkbookInteractionResult) => void, onError: (error: unknown) => void) {
  const pending = useRef(false), mounted = useMountedRef();
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const submit: FormatSubmit = async (command, propagateRejection = false) => {
    if (pending.current || !enabled) return false;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.execute(command);
      if (mounted.current) {onOutcome(result); if (result.status === "rejected") setError(result.message);}
      if (propagateRejection && result.status === "rejected") throw new Error(result.message);
      return result.status !== "rejected";
    } catch (error) {if (mounted.current) {setError(String(error)); if (!propagateRejection) onError(error);} if (propagateRejection) throw error; return false;}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return {busy, error, submit};
}

/** Custom font family (and font size unless the toolbar shows it inline), text color and fill color as typed values. */
function TextStyleFields({session, displayLanguage, inlineFonts, busy, submit, close, returnFocusToGrid}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; inlineFonts: boolean; busy: boolean; submit: FormatSubmit;
  close(): void; returnFocusToGrid?: () => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const fontListId = useId();
  return <div className="flex flex-col gap-3">
    <datalist id={fontListId}>{FONT_FAMILY_OPTIONS.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}</datalist>
    {fields.filter(([field]) => !inlineFonts || field !== "fontSize").map(([field, label]) => <FieldForm key={`${snapshot.activeSheetId}:${model.activeCellLabel}:${field}`} label={inlineFonts && field === "fontFamily" ? `${t(label)} (${t("toolbar.fontFamily.custom")})` : t(label)}
      value={String((field === "textColor" || field === "bgColor" ? (typeof model.activeCellFormat?.[field] === "string" ? model.activeCellFormat[field] : "") : model.activeCellFormat?.[field]) ?? (field === "fontSize" ? model.currentFontSize : ""))}
      list={field === "fontFamily" ? fontListId : undefined} disabled={!model.enabled || busy} applyLabel={t("sheet.tabColorApply")}
      onSubmit={async value => {
        // Only an applied value closes the popover and returns to the grid; a rejected draft stays visible.
        const applied = await submit({kind: "session.formatSelection", format: {[field]: value === "" ? null : field === "fontSize" ? Number(value) : value}});
        if (applied) {close(); returnFocusToGrid?.();}
        return applied;
      }}>
      {field === "fontSize" && model.fontSizeSteps.map(option => <button key={option.delta} type="button" disabled={!option.enabled || busy}
        className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" aria-label={t(option.delta < 0 ? "toolbar.fontSize.decrease" : "toolbar.fontSize.increase")}
        onClick={() => {void submit(option.command);}}>{option.delta < 0 ? "−" : "+"}</button>)}
    </FieldForm>)}
  </div>;
}

/**
 * Text and fill color pickers. Standalone, they also carry the text style popover's trigger; in the workspace toolbar
 * (`inlineFonts`) font controls are inline and the text style fields open from Format > Text and cell style.
 */
export function WorkbookFontColorControls({session, displayLanguage, onOutcome, onError, returnFocusToGrid, inlineFonts = false}: {
  inlineFonts?: boolean;
  returnFocusToGrid?: () => void;
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const {busy, error, submit} = useFormatSubmit(session, model.enabled, onOutcome, onError);
  return <><fieldset data-testid="workbook-font-color-pickers" className="flex gap-1" disabled={!model.enabled || busy}>
    {(["textColor", "bgColor"] as const).map(field => {
      const text = field === "textColor", format = model.colors;
      return <ColorPickerButton key={field} title={t(text ? "toolbar.textColor" : "toolbar.backgroundColor")}
        menuLabel={t(text ? "toolbar.textColorOptions" : "toolbar.backgroundColorOptions")}
        getSwatchAriaLabel={color => t(text ? "toolbar.useTextColor" : "toolbar.useBackgroundColor", {color})}
        moreColorsInputLabel={t(text ? "toolbar.textColorMoreColors" : "toolbar.backgroundColorMoreColors")}
        moreColorsLabel={t("toolbar.moreColors")} customColorsLabel={t("toolbar.customColors")} resetLabel={t("toolbar.reset")}
        moreColorsInputTestId={text ? "text-color-more-input" : "background-color-more-input"}
        color={format?.[field]} defaultColor={text ? "#000000" : "#ffffff"} customColors={[...snapshot.workbook.customColors]}
        theme={cellColorPickerTheme(model.colorPickers[field], displayLanguage,
          color => submit({kind: "session.formatSelection", format: {[field]: color}}, true))}
        icon={text ? <TextColorIcon color={format?.textColor} /> : <FillColorIcon color={format?.bgColor} />}
        onChange={color => submit({kind: "session.formatSelection", format: {[field]: color ?? null}}, true)}
        onRememberCustomColor={color => submit({kind: "workbook.rememberColor", color}, true)} />;
    })}
  </fieldset>{inlineFonts ? null : <ToolbarPopover testId="workbook-font-color-controls" label={t("toolbar.group.textStyle")} dialogLabel={t("toolbar.group.textStyle")}>
    {/* Applying a field returns focus to the grid and closes the popover. */}
    {close => <TextStyleFields session={session} displayLanguage={displayLanguage} inlineFonts={false} busy={busy} submit={submit} close={close} returnFocusToGrid={returnFocusToGrid} />}
  </ToolbarPopover>}{error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}</>;
}

/** The text style fields for the workspace, opened from Format > Text and cell style and anchored below the toolbar. */
export function WorkbookTextStylePopover({session, displayLanguage, onOutcome, onError, returnFocusToGrid, open, anchorRef, onClose}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
  returnFocusToGrid(): void; open: boolean; anchorRef: RefObject<HTMLElement | null>; onClose(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const {busy, error, submit} = useFormatSubmit(session, model.enabled, onOutcome, onError);
  return <DialogPopover header open={open} anchorRef={anchorRef} onClose={onClose} onReturnFocus={returnFocusToGrid} testId="workbook-font-color-controls-panel"
    dialogLabel={t("toolbar.group.textStyle")}>
    {close => <><TextStyleFields session={session} displayLanguage={displayLanguage} inlineFonts busy={busy} submit={submit} close={close} returnFocusToGrid={returnFocusToGrid} />
      {error ? <InlineError className="mt-2">{error}</InlineError> : null}</>}
  </DialogPopover>;
}
