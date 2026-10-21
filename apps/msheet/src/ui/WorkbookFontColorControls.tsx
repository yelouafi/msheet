import {ToolbarOverflowContent} from "./WorkbookToolbar";
import {ColorPickerButton} from "./ColorPickerButton";
import {TextColorIcon, FillColorIcon} from "./icons";
import {useDetailsPopup} from "./use-details-popup";
import {useMountedRef} from "./use-mounted-ref";
import {useEffect, useId, useRef, useState, useSyncExternalStore, type ReactNode} from "react";
import {FONT_FAMILY_OPTIONS} from "./font-family-options";
import {getWorkbookToolbarFormattingReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import type {WorkbookInteractionResult} from "@msheet/interaction";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {cellColorPickerTheme} from "./color-picker-theme";

const fields = [["fontFamily", "toolbar.fontFamily.label"], ["fontSize", "toolbar.fontSize.label"], ["textColor", "toolbar.textColor"], ["bgColor", "toolbar.backgroundColor"]] as const;

function FieldForm({label, value, disabled, applyLabel, onSubmit, children, list}: {
  label: string; value: string; disabled: boolean; applyLabel: string; onSubmit: (value: string) => void; children?: ReactNode; list?: string;
}) {
  const [draft, setDraft] = useState(value);
  useEffect(() => {setDraft(value);}, [value]);
  return <form className="grid grid-cols-[minmax(0,1fr)_auto] items-end gap-2" onSubmit={event => {event.preventDefault(); if (!disabled) onSubmit(draft);}}>
    <label className="text-sm">{label}<input aria-label={label} disabled={disabled} value={draft} list={list}
      className="mt-1 w-full rounded border border-gray-300 p-1" onChange={event => setDraft(event.target.value)} /></label>
    <button type="submit" aria-label={`${applyLabel}: ${label}`} disabled={disabled} className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40">{applyLabel}</button>
    {children}
  </form>;
}

export function WorkbookFontColorControls({session, displayLanguage, onOutcome, onError, returnFocusToGrid, inlineFonts = false}: {
  inlineFonts?: boolean;
  returnFocusToGrid?: () => void;
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onOutcome: (result: WorkbookInteractionResult) => void; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarFormattingReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const pending = useRef(false), mounted = useMountedRef(), fontListId = useId();
  const [busy, setBusy] = useState(false), [error, setError] = useState<string>();
  const {root, left, measure, onKeyDown} = useDetailsPopup(256);
  const submit = async (command: Parameters<WorkbookSession["execute"]>[0], propagateRejection = false) => {
    if (pending.current || !model.enabled) return false;
    pending.current = true; setBusy(true); setError(undefined);
    try {
      const result = await session.execute(command);
      if (mounted.current) {onOutcome(result); if (result.status === "rejected") setError(result.message);}
      if (propagateRejection && result.status === "rejected") throw new Error(result.message);
      return result.status !== "rejected";
    } catch (error) {if (mounted.current) {setError(String(error)); if (!propagateRejection) onError(error);} if (propagateRejection) throw error; return false;}
    finally {pending.current = false; if (mounted.current) setBusy(false);}
  };
  return <><fieldset className="flex gap-1" disabled={!model.enabled || busy}>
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
  </fieldset><ToolbarOverflowContent><details data-testid="workbook-font-color-controls" ref={root} className="relative" onToggle={measure} onKeyDown={onKeyDown}>
    <summary className="cursor-pointer rounded px-2 py-1 text-sm hover:bg-gray-100">{t("toolbar.group.textStyle")}</summary>
    <div style={{left}} className="absolute top-full z-50 mt-1 flex max-h-[65vh] w-64 max-w-[85vw] flex-col gap-3 overflow-auto rounded border border-gray-200 bg-white p-3 shadow-lg">
      <datalist id={fontListId}>{FONT_FAMILY_OPTIONS.map(option => <option key={option.value} value={option.value}>{option.label}</option>)}</datalist>
      {fields.filter(([field]) => !inlineFonts || field !== "fontSize").map(([field, label]) => <FieldForm key={`${snapshot.activeSheetId}:${model.activeCellLabel}:${field}`} label={inlineFonts && field === "fontFamily" ? `${t(label)} (${t("toolbar.fontFamily.custom")})` : t(label)}
        value={String((field === "textColor" || field === "bgColor" ? (typeof model.activeCellFormat?.[field] === "string" ? model.activeCellFormat[field] : "") : model.activeCellFormat?.[field]) ?? (field === "fontSize" ? model.currentFontSize : ""))}
        list={field === "fontFamily" ? fontListId : undefined} disabled={!model.enabled || busy} applyLabel={t("sheet.tabColorApply")}
        onSubmit={value => {void submit({kind: "session.formatSelection", format: {[field]: value === "" ? null : field === "fontSize" ? Number(value) : value}}); returnFocusToGrid?.();}}>
        {field === "fontSize" && model.fontSizeSteps.map(option => <button key={option.delta} type="button" disabled={!option.enabled || busy}
          className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100 disabled:opacity-40" aria-label={t(option.delta < 0 ? "toolbar.fontSize.decrease" : "toolbar.fontSize.increase")}
          onClick={() => {void submit(option.command);}}>{option.delta < 0 ? "−" : "+"}</button>)}
      </FieldForm>)}
    </div>
  </details></ToolbarOverflowContent>{error ? <p role="alert" className="text-sm text-red-700">{error}</p> : null}</>;
}
