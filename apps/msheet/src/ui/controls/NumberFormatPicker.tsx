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
} from "../spreadsheet-ui-session";
import { CheckIcon, ChevronDownIcon } from "../icons";
import { MenuGroup, MenuItem } from "../kit/Menu";
import { PopoverMenu } from "../kit/PopoverMenu";
import {useUiStrings} from "../kit/ui-language";
import {Field} from "../kit/Field";
import {TextInput} from "../kit/inputs";
import type {CommitField} from "../kit/use-commit-field";

export interface NumberFormatPickerProps {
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

/** Number (display) format choice with previews in the workbook locale; shared by the toolbar, the rule editor, pivot and chart panels. */
export function NumberFormatPicker({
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
  buttonClassName = "min-w-[108px] max-w-[176px]",
  testId = "display-format-picker-button",
  onChange,
  onCustomFormat,
}: NumberFormatPickerProps) {
  const { t } = useUiStrings();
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
        className={`flex h-[30px] items-center justify-center gap-1 rounded-md border px-1.5 text-body ${buttonClassName} ${
          value
            ? "border-accent bg-accent-subtle text-accent-hover"
            : "border-border-strong bg-surface text-fg-secondary hover:bg-surface-muted"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.numberFormat")}
        aria-label={t("toolbar.numberFormatCurrent", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
      >
        <span className="shrink-0 font-medium leading-none">123</span>
        <span className="min-w-0 truncate">{currentLabel}</span>
        <ChevronDownIcon className={`shrink-0 text-fg-muted ${open ? "rotate-180" : ""}`} />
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

/** Formats for a numeric value (pivot measures, chart data labels); "custom-format" opens the custom code entry. */
export const NUMERIC_FORMAT_OPTION_IDS = ["automatic", "number", "percent", "scientific", "currency", "currency-rounded", "custom-format"] as const;

export type NumberFormatSettings = Pick<NumberFormatPickerProps, "currencySymbol" | "locale" | "functionLanguage" | "dateOrderPreference"
  | "decimalSeparator" | "thousandsSeparator">;

/**
 * A live number format setting: the picker, plus a custom format code field shown when "Custom format" is chosen or
 * the current code is custom. The code field is the caller's commit field (its draft, commit and errors).
 */
export function NumberFormatField({settings, value, field, allowedOptionIds, pickerTestId, customTestId, disabled = false, customInputProps, onSelect}: {
  settings: NumberFormatSettings; value: string | undefined; field: CommitField; allowedOptionIds?: readonly string[];
  pickerTestId: string; customTestId: string; disabled?: boolean;
  /** Extra attributes for the code input (e.g. a popover's own-Escape marker while it holds a draft). */
  customInputProps?: Record<string, string | undefined>;
  /** A format picked from the menu; the code field's draft is dropped first. */
  onSelect(format: string | undefined): void;
}) {
  const { t } = useUiStrings();
  const [customRequested, setCustomRequested] = useState(false);
  const input = useRef<HTMLInputElement | null>(null);
  const showCustom = customRequested || field.dirty
    || isCustomDisplayFormatValue(value, settings.currencySymbol, settings.locale, settings.dateOrderPreference);
  return <>
    {/* The picker button names itself ("Number format: …"). */}
    <NumberFormatPicker {...settings} value={value} includeCustom allowedOptionIds={allowedOptionIds} testId={pickerTestId}
      rootClassName="w-full" buttonClassName="w-full justify-between px-2"
      onChange={(format) => {setCustomRequested(false); field.revert(); onSelect(format);}}
      onCustomFormat={() => {setCustomRequested(true); requestAnimationFrame(() => input.current?.focus());}} />
    {showCustom ? <Field label={t("toolbar.customFormat.title")} error={field.error}>
      <TextInput {...field.inputProps} {...customInputProps} ref={(node) => {field.inputProps.ref.current = node; input.current = node;}}
        data-testid={customTestId} maxLength={255} disabled={disabled} />
    </Field> : null}
  </>;
}
