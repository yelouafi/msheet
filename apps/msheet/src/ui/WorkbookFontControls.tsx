import {useEffect, useRef, useState} from "react";
import {getFormatFontFamilyOptions} from "./format-control-utils";
import {getUiStrings} from "./ui-messages";
import {ToolbarAdaptiveGroup} from "./WorkbookToolbar";
import {FormatShortcutButton} from "./toolbar-primitives";
import type {DisplayLanguageSetting} from "./display-language";
import type {getWorkbookToolbarFormattingReadModel, WorkbookSession} from "./spreadsheet-ui-session";

export function WorkbookFontControls({model, displayLanguage, onCommand}: {
  model: ReturnType<typeof getWorkbookToolbarFormattingReadModel>; displayLanguage?: DisplayLanguageSetting;
  onCommand(command: Parameters<WorkbookSession["execute"]>[0]): void;
}) {
  const {t} = getUiStrings(displayLanguage), [size, setSize] = useState(String(model.currentFontSize)), dirty = useRef(false);
  useEffect(() => {setSize(String(model.currentFontSize)); dirty.current = false;}, [model.currentFontSize, model.activeCellLabel]);
  const commit = () => {
    if (!dirty.current) return;
    dirty.current = false;
    if (size.trim() === "") {onCommand({kind: "session.formatSelection", format: {fontSize: null}}); return;}
    const value = Number(size);
    if (!Number.isFinite(value) || value <= 0 || !model.enabled) {setSize(String(model.currentFontSize)); return;}
    onCommand({kind: "session.formatSelection", format: {fontSize: value}});
  };
  return <>
    <ToolbarAdaptiveGroup priority="compact">
      <select aria-label={t("toolbar.fontFamily.label")} title={t("toolbar.fontFamily.label")} value={model.activeCellFormat?.fontFamily ?? ""} disabled={!model.enabled}
        className="h-7 w-[132px] rounded-md border border-gray-300 bg-white px-2 text-[13px] outline-none focus:border-blue-500 disabled:opacity-40"
        onChange={event => onCommand({kind: "session.formatSelection", format: {fontFamily: event.target.value || null}})}>
        <option value="">{t("toolbar.fontFamily.default")}</option>
        {getFormatFontFamilyOptions(model.activeCellFormat?.fontFamily, t("toolbar.fontFamily.custom")).map(option => <option key={option.value} value={option.value} style={{fontFamily: option.value}}>{option.label}</option>)}
      </select>
    </ToolbarAdaptiveGroup>
    <div className="flex items-center gap-1">
      <ToolbarAdaptiveGroup priority="compact">{model.fontSizeSteps.filter(option => option.delta < 0).map(option => <FormatShortcutButton key={option.delta} title={t("toolbar.fontSize.decrease")} disabled={!option.enabled} onClick={() => onCommand(option.command)}><span className="text-xl leading-none">−</span></FormatShortcutButton>)}</ToolbarAdaptiveGroup>
      <input aria-label={t("toolbar.fontSize.label")} title={t("toolbar.fontSize.label")} inputMode="numeric" disabled={!model.enabled}
        className="h-7 w-11 rounded-md border border-gray-300 bg-white px-1 text-center text-[13px] outline-none focus:border-blue-500 disabled:opacity-40"
        value={size} onChange={event => {dirty.current = true; setSize(event.target.value);}} onBlur={commit}
        onKeyDown={event => {
          if (event.key === "Enter") {event.preventDefault(); commit(); event.currentTarget.blur();}
          if (event.key === "Escape") {event.preventDefault(); event.stopPropagation(); dirty.current = false; setSize(String(model.currentFontSize)); event.currentTarget.blur();}
        }} />
      <ToolbarAdaptiveGroup priority="compact">{model.fontSizeSteps.filter(option => option.delta > 0).map(option => <FormatShortcutButton key={option.delta} title={t("toolbar.fontSize.increase")} disabled={!option.enabled} onClick={() => onCommand(option.command)}><span className="text-xl leading-none">+</span></FormatShortcutButton>)}</ToolbarAdaptiveGroup>
    </div>
  </>;
}
