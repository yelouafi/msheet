import {getWorkbookFormatOptionsReadModel, type CellWrapStyle} from "../spreadsheet-ui-session";
import {CheckIcon, WrapStyleIcon} from "../icons";
import {MenuGroup, MenuItem} from "../kit/Menu";
import {useUiStrings} from "../kit/ui-language";
import {WorkbookToolbarMenu} from "../WorkbookToolbarMenu";

const {wrapStyles} = getWorkbookFormatOptionsReadModel();

/**
 * Text wrapping (overflow, wrap, clip) shared by the toolbar and the conditional-format editor; the current mode is
 * checked. `inherit` adds "Automatic" (`undefined`: the rule leaves the cell's own mode).
 */
export function WrapPicker({value, inherit = false, disabled = false, onChange}: {
  value: CellWrapStyle | undefined; inherit?: boolean; disabled?: boolean; onChange(value: CellWrapStyle | undefined): void;
}) {
  const {t} = useUiStrings();
  const item = (option: CellWrapStyle) => <MenuItem key={option} role="menuitemradio" checked={option === value} icon={option === value ? <CheckIcon /> : null}
    onClick={() => onChange(option)}><WrapStyleIcon value={option} /><span className="min-w-0 truncate">{t(`toolbar.textWrapping.${option}`)}</span></MenuItem>;
  return <WorkbookToolbarMenu label={t("toolbar.textWrapping.label")} icon={<WrapStyleIcon value={value ?? "overflow"} />} disabled={disabled}>
    {inherit ? <>
      <MenuItem role="menuitemradio" checked={value === undefined} icon={value === undefined ? <CheckIcon /> : null} onClick={() => onChange(undefined)}>
        <span className="min-w-0 truncate">{t("toolbar.displayFormat.automatic")}</span>
      </MenuItem>
      <MenuGroup separated>{wrapStyles.map(item)}</MenuGroup>
    </> : wrapStyles.map(item)}
  </WorkbookToolbarMenu>;
}
