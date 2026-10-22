import {BorderPresetIcon, GridlinesIcon} from "../icons";
import {MenuItem} from "../kit/Menu";
import {useUiStrings} from "../kit/ui-language";
import {WorkbookToolbarMenu} from "../WorkbookToolbarMenu";
import type {getWorkbookToolbarBordersReadModel} from "../spreadsheet-ui-session";

type BorderPreset = ReturnType<typeof getWorkbookToolbarBordersReadModel>["presets"][number];

/** The border presets menu (all, outside, inside, ... none), each with its icon; presets and commands come from session. */
export function BorderPicker({presets, disabled = false, testId, onSelect}: {
  presets: readonly BorderPreset[]; disabled?: boolean; testId?: string; onSelect(preset: BorderPreset): void;
}) {
  const {t} = useUiStrings();
  return <WorkbookToolbarMenu testId={testId} label={t("toolbar.borders.label")} icon={<GridlinesIcon />} disabled={disabled}>
    {presets.map(option => <MenuItem key={option.preset} disabled={!option.enabled} icon={<BorderPresetIcon preset={option.preset} />}
      onClick={() => onSelect(option)}>{t(`toolbar.border.${option.preset}`)}</MenuItem>)}
  </WorkbookToolbarMenu>;
}
