import {
  useCallback,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  isCustomDisplayFormatValue,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "./icons";
import { MenuGroup, MenuItem } from "./kit/Menu";
import { PopoverMenu } from "./kit/PopoverMenu";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

export interface DisplayFormatPickerProps {
  displayLanguage?: DisplayLanguageSetting;
  value: string | undefined;
  currencySymbol: string;
  locale: string | undefined;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  includeCustom?: boolean;
  allowedOptionIds?: readonly string[];
  rootClassName?: string;
  buttonClassName?: string;
  testId?: string;
  onChange: (value: string | undefined) => void;
  onCustomFormat?: () => void;
}

export function DisplayFormatPickerView({
  displayLanguage,
  value,
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  includeCustom = false,
  allowedOptionIds,
  rootClassName = "",
  buttonClassName = "w-[108px]",
  testId = "display-format-picker-button",
  onChange,
  onCustomFormat,
}: DisplayFormatPickerProps) {
  const { t } = getUiStrings(displayLanguage);
  const [open, setOpen] = useState(false);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const currentLabel = getDisplayFormatUiLabel(value, currencySymbol, locale, dateOrderPreference, t);
  const menuSections = useMemo(
    () => getDisplayFormatMenuSections({
      currencySymbol,
      locale,
      dateOrderPreference,
      includeCustom,
    })
      .map((section) => section.filter((option) => (
        !allowedOptionIds || allowedOptionIds.includes(option.id)
      )))
      .filter((section) => section.length > 0),
    [
      allowedOptionIds,
      currencySymbol,
      dateOrderPreference,
      includeCustom,
      locale,
    ],
  );
  const close = useCallback(() => setOpen(false), []);

  return (
    <div className={`relative ${rootClassName}`}>
      <button
        type="button"
        ref={buttonRef}
        data-testid={testId}
        className={`flex h-[30px] items-center justify-center gap-1 rounded-md border px-1.5 text-[13px] ${buttonClassName} ${
          value
            ? "border-blue-500 bg-blue-50 text-blue-700"
            : "border-gray-300 bg-white text-gray-700 hover:bg-gray-50"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.numberFormat")}
        aria-label={t("toolbar.numberFormatCurrent", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
      >
        <span className="shrink-0 text-[15px] font-medium leading-none">123</span>
        <span className="min-w-0 truncate">{currentLabel}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      <PopoverMenu open={open} anchorRef={buttonRef} onClose={close} label={t("toolbar.numberFormatOptions")} popoverClassName="w-71" maxHeight={300}>
        {menuSections.map((section, sectionIndex) => (
          <MenuGroup key={sectionIndex} separated={sectionIndex > 0}>
            {section.map((option) => {
              const selected = option.kind === "custom"
                ? isCustomDisplayFormatValue(value, currencySymbol, locale, dateOrderPreference)
                : option.displayFormat === value || (!option.displayFormat && !value);
              const preview = getDisplayFormatPreview(option, locale, dateOrderPreference, decimalSeparator, thousandsSeparator, functionLanguage);
              return (
                <MenuItem
                  key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                  role={option.kind === "custom" ? "menuitem" : "menuitemradio"}
                  checked={selected}
                  icon={selected ? <CheckIcon /> : null}
                  onClick={(event) => {
                    if (option.kind !== "custom") {onChange(option.displayFormat); return;}
                    // The custom format dialog takes focus, so the picker closes without refocusing its button.
                    event.preventDefault(); close(); onCustomFormat?.();
                  }}
                >
                  <span className="min-w-0 flex-1 truncate">{t(option.labelKey)}</span>
                  {preview ? <span className="max-w-30 truncate text-control text-fg-muted">{preview}</span> : null}
                </MenuItem>
              );
            })}
          </MenuGroup>
        ))}
      </PopoverMenu>
    </div>
  );
}
