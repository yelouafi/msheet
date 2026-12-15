import {DialogPopover} from "./ToolbarPopover";
import {useEffect, useId, useState, useSyncExternalStore, type RefObject} from "react";
import {getWorkbookToolbarBordersReadModel, type WorkbookSession} from "./spreadsheet-ui-session";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import {ColorPicker} from "./controls/ColorPicker";
import {cellColorPickerTheme} from "./controls/color-picker-theme";

/** Border line style and color for the next border preset, opened from the Format menu ("Border options…"). */
export function WorkbookBorderStylePopover({session, displayLanguage, onError, open, anchorRef, onClose, onReturnFocus}: {
  session: WorkbookSession; displayLanguage?: DisplayLanguageSetting; onError: (error: unknown) => void;
  open: boolean; anchorRef: RefObject<HTMLElement | null>; onClose(): void; onReturnFocus(): void;
}) {
  const snapshot = useSyncExternalStore(session.subscribe, session.snapshot), model = getWorkbookToolbarBordersReadModel(snapshot), {t} = getUiStrings(displayLanguage);
  const colorLabelId = useId();
  const [color, setColor] = useState(model.colorPicker.rgbSelection ?? ""), [invalid, setInvalid] = useState(false);
  useEffect(() => {setColor(model.colorPicker.rgbSelection ?? ""); setInvalid(false);}, [model.colorPicker.key]);
  return <DialogPopover header open={open} anchorRef={anchorRef} onClose={onClose} onReturnFocus={onReturnFocus} testId="workbook-border-style-controls-panel"
    dialogLabel={t("toolbar.borders.options")} className="w-80 max-w-[85vw]">
    <fieldset disabled={!model.enabled} className="flex min-w-0 flex-col gap-2">
      <label className="text-sm">{t("toolbar.borders.thickness")}
        <select aria-label={t("toolbar.borders.thickness")} className="mt-1 w-full rounded border border-border-strong p-1" value={model.strokes.find(stroke => stroke.active)?.id ?? ""}
          onChange={event => {const stroke = model.strokes.find(stroke => stroke.id === event.target.value); if (stroke?.enabled) {
            try {session.setBorderStyle(stroke.style);} catch (error) {onError(error);}
          }}}>
          <option value="" disabled>{t("toolbar.borders.thicknessOptions")}</option>
          {model.strokes.map(stroke => <option key={stroke.id} value={stroke.id}>{t(`toolbar.borderStroke.${stroke.id}`)}</option>)}
        </select>
      </label>
      {/* The color: its label, then the swatch picker, the typed value and Apply on one row (the picker stays outside the form). */}
      <div role="group" aria-labelledby={colorLabelId} className="flex flex-col gap-1">
        <span id={colorLabelId} className="text-sm">{t("toolbar.borders.color")}</span>
        <div className="flex items-center gap-2">
        <ColorPicker title={t("toolbar.borders.color")} menuLabel={t("toolbar.borders.color")}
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
          <form className="flex min-w-0 flex-1 items-center gap-2" onSubmit={event => {
            event.preventDefault();
            if (!model.enabled) return;
            try {session.setBorderStyle({color}); setColor(getWorkbookToolbarBordersReadModel(session.snapshot()).color); setInvalid(false);}
            catch {setInvalid(true);}
          }}>
            <input aria-label={t("toolbar.borders.color")} aria-invalid={invalid || undefined}
              className="w-0 min-w-0 flex-1 rounded border border-border-strong p-1" value={color} onChange={event => {setColor(event.target.value); setInvalid(false);}} />
            <button type="submit" className="rounded border border-border px-2 py-1 text-sm hover:bg-surface-hover">{t("sheet.tabColorApply")}</button>
          </form>
        </div>
      </div>
    </fieldset>
  </DialogPopover>;
}
