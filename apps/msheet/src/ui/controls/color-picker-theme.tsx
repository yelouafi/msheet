import type {ColorSpec, WorkbookColorPickerReadModel} from "../spreadsheet-ui-session";
import type {ColorPickerChangeResult} from "./color-picker-menu";
import {getUiStrings} from "../ui-messages";
import type {DisplayLanguageSetting} from "../display-language";

export interface ColorPickerTheme {
  model: WorkbookColorPickerReadModel;
  sectionLabel: string;
  rgbLabel: string;
  applyLabel: string;
  invalidLabel: string;
  currentLabel: string;
  label(spec: ColorSpec): string;
  onChange(spec: ColorSpec): ColorPickerChangeResult;
}

/** Only ordinary cell controls opt in; other picker consumers remain RGB. */
export function cellColorPickerTheme(model: WorkbookColorPickerReadModel, language: DisplayLanguageSetting | undefined,
  onChange: ColorPickerTheme["onChange"]): ColorPickerTheme {
  const {t} = getUiStrings(language);
  const label = (spec: ColorSpec) => typeof spec === "string" ? `${t("colorPicker.rgb")}: ${spec}`
    : `${t("colorPicker.theme")}: ${t(`colorThemes.${spec.slot}`)}${spec.tint === undefined ? "" : `, ${t("colorPicker.tint")} ${spec.tint > 0 ? "+" : ""}${Math.round(spec.tint * 100)}% (${spec.tint})`}`;
  return {model, sectionLabel: t("colorPicker.theme"), rgbLabel: t("colorPicker.rgb"), applyLabel: t("sheet.tabColorApply"), invalidLabel: t("colorThemes.invalid"), label, onChange,
    currentLabel: `${t(model.explicit ? "colorPicker.current" : model.source === "hyperlink" ? "colorPicker.hyperlink" : "colorPicker.inherited")}: ${model.spec === undefined ? t("colorPicker.none") : label(model.spec)}`};
}

export function ThemeColorSwatches({theme, select}: {theme: ColorPickerTheme; select(spec: ColorSpec): void}) {
  return <>
    <p className="mb-2 flex items-center gap-2 text-xs text-gray-700" title={theme.currentLabel} aria-label={theme.currentLabel}>
      <span aria-hidden="true" className="h-5 w-5 shrink-0 rounded border" style={{backgroundColor: theme.model.preview}} />
      <span>{theme.currentLabel}</span>
    </p>
    <div className="mb-1.5 text-xs font-medium">{theme.sectionLabel}</div>
    <div className="mb-3 grid grid-cols-12 gap-1">
      {theme.model.options.map(option => <button key={option.key} type="button" role="menuitemradio" aria-checked={option.active}
        aria-label={theme.label(option.spec)} title={theme.label(option.spec)} data-color-key={option.key}
        className={`h-5 min-w-0 rounded-sm border border-gray-200 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-700 ${option.active ? "ring-2 ring-blue-500 ring-offset-1" : ""}`}
        style={{backgroundColor: option.preview}} onClick={() => select(option.spec)} />)}
    </div>
    <div className="mb-1.5 text-xs font-medium">{theme.rgbLabel}</div>
  </>;
}
