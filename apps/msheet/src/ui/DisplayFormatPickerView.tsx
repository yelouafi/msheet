import {
  useId,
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
import {
  useFixedDropdownDismissal,
  useFixedDropdownPosition,
} from "./format-picker-primitives";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

const DISPLAY_FORMAT_PICKER_MAX_HEIGHT = 300;
const DISPLAY_FORMAT_PICKER_WIDTH = 284;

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
  const rootRef = useRef<HTMLDivElement | null>(null);
  const buttonRef = useRef<HTMLButtonElement | null>(null);
  const menuId = useId();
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
  const position = useFixedDropdownPosition({
    open,
    anchorRef: buttonRef,
    width: DISPLAY_FORMAT_PICKER_WIDTH,
    maxHeight: DISPLAY_FORMAT_PICKER_MAX_HEIGHT,
    minHeight: 160,
  });
  useFixedDropdownDismissal(open, rootRef, buttonRef, setOpen);

  return (
    <div ref={rootRef} className={`relative ${rootClassName}`}>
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
        aria-controls={menuId}
      >
        <span className="shrink-0 text-[15px] font-medium leading-none">123</span>
        <span className="min-w-0 truncate">{currentLabel}</span>
        <ChevronDownIcon className={`shrink-0 text-gray-500 ${open ? "rotate-180" : ""}`} />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.numberFormatOptions")}
          className="fixed z-50 overflow-y-auto rounded-md border border-gray-300 bg-white py-1 shadow-lg"
          style={{
            top: position?.top ?? 0,
            left: position?.left ?? 0,
            width: position?.width ?? DISPLAY_FORMAT_PICKER_WIDTH,
            maxHeight: position?.maxHeight ?? DISPLAY_FORMAT_PICKER_MAX_HEIGHT,
            visibility: position ? "visible" : "hidden",
          }}
        >
          {menuSections.map((section, sectionIndex) => (
            <div
              key={sectionIndex}
              className={sectionIndex > 0 ? "border-t border-gray-200 py-1" : "py-1"}
            >
              {section.map((option) => {
                const selected = option.kind === "custom"
                  ? isCustomDisplayFormatValue(
                      value,
                      currencySymbol,
                      locale,
                      dateOrderPreference,
                    )
                  : option.displayFormat === value
                    || (!option.displayFormat && !value);
                const preview = getDisplayFormatPreview(
                  option,
                  locale,
                  dateOrderPreference,
                  decimalSeparator,
                  thousandsSeparator,
                  functionLanguage,
                );
                return (
                  <button
                    key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                    type="button"
                    role={option.kind === "custom"
                      ? "menuitem"
                      : "menuitemradio"}
                    aria-checked={option.kind === "custom"
                      ? undefined
                      : selected}
                    className={`relative grid min-h-[30px] w-full grid-cols-[minmax(0,1fr)_auto] items-center gap-2 px-8 py-1 text-left text-[13px] ${
                      selected
                        ? "bg-blue-50 text-blue-700"
                        : "text-gray-800 hover:bg-gray-50"
                    }`}
                    onClick={() => {
                      if (option.kind === "custom") {
                        onCustomFormat?.();
                      } else {
                        onChange(option.displayFormat);
                      }
                      setOpen(false);
                      window.requestAnimationFrame(() => buttonRef.current?.focus());
                    }}
                  >
                    <span className="absolute left-2 flex h-4 w-4 items-center justify-center">
                      {selected ? <CheckIcon /> : null}
                    </span>
                    <span className="min-w-0 truncate">{t(option.labelKey)}</span>
                    {preview ? (
                      <span className="max-w-[120px] truncate text-[12px] text-gray-500">
                        {preview}
                      </span>
                    ) : null}
                  </button>
                );
              })}
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
}
