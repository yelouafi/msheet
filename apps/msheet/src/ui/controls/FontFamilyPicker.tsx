import {FONT_FAMILY_OPTIONS} from "../font-family-options";
import {Select} from "../kit/inputs";
import {useUiStrings} from "../kit/ui-language";

/** The offered families (an app list: which fonts exist is a browser matter), with an unknown current family first. */
export function getFontFamilyOptions(value: string | undefined, customLabel: string): ReadonlyArray<{label: string; value: string}> {
  if (!value || FONT_FAMILY_OPTIONS.some(option => option.value === value)) return FONT_FAMILY_OPTIONS;
  return [{label: customLabel, value}, ...FONT_FAMILY_OPTIONS];
}

/** Font family choice shared by the toolbar and the conditional-format editor; "Default" (no family) is `undefined`. */
export function FontFamilyPicker({value, disabled, className, onChange}: {
  value: string | undefined; disabled?: boolean; className?: string; onChange(value: string | undefined): void;
}) {
  const {t} = useUiStrings(), label = t("toolbar.fontFamily.label");
  return <Select aria-label={label} title={label} value={value ?? ""} disabled={disabled} className={className ?? "w-33"}
    onChange={event => onChange(event.target.value || undefined)}>
    <option value="">{t("toolbar.fontFamily.default")}</option>
    {getFontFamilyOptions(value, t("toolbar.fontFamily.custom")).map(option =>
      <option key={option.value} value={option.value} style={{fontFamily: option.value}}>{option.label}</option>)}
  </Select>;
}
