import {
  useId,
  useRef,
  useState,
} from "react";
import {
  DISPLAY_FORMAT_PERCENT_VALUE,
  getCurrencyDisplayFormatValue,
  getDisplayFormatUiLabel,
  stepDisplayFormatDecimalPlaces,
  type CellData,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ChevronDownIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";
import { CustomDisplayFormatModal } from "./toolbar-custom-display-format-modal";
import { DecimalStepIcon } from "./toolbar-decimal-step-icon";
import { DisplayFormatMenu } from "./toolbar-display-format-menu";
import {
  FormatShortcutButton,
  useDismissibleMenu,
} from "./toolbar-primitives";

export function DisplayFormatControls({
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  value,
  onChange,
}: {
  currencySymbol: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellData;
  previewCellLabel: string;
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [customFormatOpen, setCustomFormatOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const currentLabel = getDisplayFormatUiLabel(value, currencySymbol, locale, dateOrderPreference, t);
  const currencyDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol);
  const currencyRoundedDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol, true);
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative flex items-center gap-1">
      <FormatShortcutButton
        title={t("toolbar.currencyFormat")}
        active={value === currencyDisplayFormat || value === currencyRoundedDisplayFormat}
        onClick={() => onChange(currencyDisplayFormat)}
      >
        {currencySymbol}
      </FormatShortcutButton>
      <FormatShortcutButton
        title={t("toolbar.percentFormat")}
        active={value === DISPLAY_FORMAT_PERCENT_VALUE}
        onClick={() => onChange(DISPLAY_FORMAT_PERCENT_VALUE)}
      >
        %
      </FormatShortcutButton>
      <FormatShortcutButton
        title={t("toolbar.decreaseDecimalPlaces")}
        onClick={() => onChange(stepDisplayFormatDecimalPlaces(value, -1))}
      >
        <DecimalStepIcon direction="down" />
      </FormatShortcutButton>
      <FormatShortcutButton
        title={t("toolbar.increaseDecimalPlaces")}
        onClick={() => onChange(stepDisplayFormatDecimalPlaces(value, 1))}
      >
        <DecimalStepIcon direction="up" />
      </FormatShortcutButton>
      <button
        type="button"
        data-testid="display-format-button"
        className={`flex h-[28px] items-center justify-center gap-1 rounded-md px-2 text-[13px] text-gray-700 transition-colors ${
          open
            ? "bg-gray-200"
            : "hover:bg-gray-200 active:bg-gray-300"
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.numberFormat")}
        aria-label={t("toolbar.numberFormatCurrent", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span className="font-medium tracking-tight text-[15px] leading-none text-gray-700">
          123
        </span>
        <ChevronDownIcon />
      </button>
      {open ? (
        <DisplayFormatMenu
          id={menuId}
          currencySymbol={currencySymbol}
          locale={locale}
          functionLanguage={functionLanguage}
          dateOrderPreference={dateOrderPreference}
          decimalSeparator={decimalSeparator}
          thousandsSeparator={thousandsSeparator}
          value={value}
          onCustomFormat={() => {
            setOpen(false);
            setCustomFormatOpen(true);
          }}
          onSelectFormat={(displayFormat) => {
            onChange(displayFormat);
            setOpen(false);
          }}
        />
      ) : null}
      {customFormatOpen ? (
        <CustomDisplayFormatModal
          initialValue={value ?? ""}
          locale={locale}
          functionLanguage={functionLanguage}
          dateOrderPreference={dateOrderPreference}
          decimalSeparator={decimalSeparator}
          thousandsSeparator={thousandsSeparator}
          previewCell={previewCell}
          previewCellLabel={previewCellLabel}
          onCancel={() => setCustomFormatOpen(false)}
          onSave={(nextValue) => {
            onChange(nextValue);
            setCustomFormatOpen(false);
          }}
        />
      ) : null}
    </div>
  );
}
