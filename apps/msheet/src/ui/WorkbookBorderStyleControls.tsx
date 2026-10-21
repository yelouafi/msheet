import {useDetailsPopup} from "./use-details-popup";
import {useEffect, useState, useSyncExternalStore} from "react";
import {getWorkbookToolbarBordersReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ColorPickerButton} from "./ColorPickerButton";
import {cellColorPickerTheme} from "./color-picker-theme";

export function WorkbookBorderStyleControls({session, displayLanguage, onError}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarBordersReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const [color, setColor] = useState(model.colorPicker.rgbSelection ?? ""), [invalid, setInvalid] = useState(false);
  useEffect(() => {setColor(model.colorPicker.rgbSelection ?? ""); setInvalid(false);}, [model.colorPicker.key]);
  const {root, left, measure, onKeyDown} = useDetailsPopup(240);
  return <details data-testid="workbook-border-style-controls" ref={root} onToggle={measure} className="relative" onKeyDown={onKeyDown}>
    <summary className="cursor-pointer rounded px-2 py-1 text-sm hover:bg-gray-100">{t("toolbar.borders.options")}</summary>
    <fieldset disabled={!model.enabled} style={{left}} className="absolute left-0 top-full z-50 mt-1 flex w-60 max-w-[85vw] flex-col gap-2 rounded border border-gray-200 bg-white p-3 shadow-lg">
      <label className="text-sm">{t("toolbar.borders.thickness")}
        <select aria-label={t("toolbar.borders.thickness")} className="mt-1 w-full rounded border border-gray-300 p-1" value={model.strokes.find(stroke => stroke.active)?.id ?? ""}
          onChange={event => {const stroke = model.strokes.find(stroke => stroke.id === event.target.value); if (stroke?.enabled) {
            try {session.setBorderStyle(stroke.style);} catch (error) {onError(error);}
          }}}>
          <option value="" disabled>{t("toolbar.borders.thicknessOptions")}</option>
          {model.strokes.map(stroke => <option key={stroke.id} value={stroke.id}>{t(`toolbar.borderStroke.${stroke.id}`)}</option>)}
        </select>
      </label>
      <ColorPickerButton title={t("toolbar.borders.color")} menuLabel={t("toolbar.borders.color")}
        color={model.color} defaultColor={model.color} customColors={snapshot.workbook.customColors}
        getSwatchAriaLabel={color => `${t("colorPicker.rgb")}: ${color}`}
        moreColorsLabel={t("toolbar.moreColors")} moreColorsInputLabel={`${t("toolbar.borders.color")} (${t("toolbar.moreColors")})`}
        customColorsLabel={t("toolbar.customColors")} resetLabel={t("toolbar.reset")} moreColorsInputTestId="border-color-more-input"
        icon={<span aria-hidden="true" className="h-4 w-4 rounded border" style={{backgroundColor: model.color}} />}
        theme={cellColorPickerTheme(model.colorPicker, displayLanguage, color => {session.setBorderStyle({color});})}
        onChange={color => {session.setBorderStyle({color: color ?? model.resetColor});}}
        onRememberCustomColor={async color => {
          const result = await session.execute({kind: "workbook.rememberColor", color});
          if (result.status === "rejected") throw Error(result.message);
        }} />
      <form className="flex flex-col gap-2" onSubmit={event => {
        event.preventDefault();
        if (!model.enabled) return;
        try {session.setBorderStyle({color}); setColor(getWorkbookToolbarBordersReadModel(session.snapshot()).color); setInvalid(false);}
        catch {setInvalid(true);}
      }}>
        <label className="text-sm">{t("toolbar.borders.color")}<input aria-label={t("toolbar.borders.color")} aria-invalid={invalid || undefined}
          className="mt-1 w-full rounded border border-gray-300 p-1" value={color} onChange={event => {setColor(event.target.value); setInvalid(false);}} /></label>
        <button type="submit" className="rounded border border-gray-200 px-2 py-1 text-sm hover:bg-gray-100">{t("sheet.tabColorApply")}</button>
      </form>
    </fieldset>
  </details>;
}
