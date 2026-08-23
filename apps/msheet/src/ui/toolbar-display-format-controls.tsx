import {
  useId,
  useRef,
  useState,
} from "react";
import {
  getDisplayFormatUiLabel,
  type CellReadView,
  type SpreadsheetSettings,
  type SpreadsheetToolbarDisplayFormatShortcut,
  type SpreadsheetToolbarFormattingCommand,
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
  compact = false,
  condensed = false,
  currencySymbol,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  value,
  shortcuts,
  onDispatchCommand,
}: {
  compact?: boolean;
  condensed?: boolean;
  currencySymbol: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellReadView;
  previewCellLabel: string;
  value: string | undefined;
  shortcuts: readonly SpreadsheetToolbarDisplayFormatShortcut[];
  onDispatchCommand: (command: SpreadsheetToolbarFormattingCommand) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [customFormatOpen, setCustomFormatOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const currentLabel = getDisplayFormatUiLabel(value, currencySymbol, locale, dateOrderPreference, t);
  const currencyShortcut = shortcuts.find((shortcut) => shortcut.id === "currency");
  const percentShortcut = shortcuts.find((shortcut) => shortcut.id === "percent");
  const decreaseDecimalShortcut = shortcuts.find((shortcut) => shortcut.id === "decreaseDecimalPlaces");
  const increaseDecimalShortcut = shortcuts.find((shortcut) => shortcut.id === "increaseDecimalPlaces");
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative flex items-center gap-1">
      {!condensed ? (
        <>
          <FormatShortcutButton
            title={t("toolbar.currencyFormat")}
            active={currencyShortcut?.active}
            disabled={!currencyShortcut?.enabled}
            onClick={() => currencyShortcut ? onDispatchCommand(currencyShortcut.command) : undefined}
          >
            {currencySymbol}
          </FormatShortcutButton>
          <FormatShortcutButton
            title={t("toolbar.percentFormat")}
            active={percentShortcut?.active}
            disabled={!percentShortcut?.enabled}
            onClick={() => percentShortcut ? onDispatchCommand(percentShortcut.command) : undefined}
          >
            %
          </FormatShortcutButton>
        </>
      ) : null}
      {!compact ? (
        <>
          <FormatShortcutButton
            title={t("toolbar.decreaseDecimalPlaces")}
            disabled={!decreaseDecimalShortcut?.enabled}
            onClick={() => decreaseDecimalShortcut
              ? onDispatchCommand(decreaseDecimalShortcut.command)
              : undefined}
          >
            <DecimalStepIcon direction="down" />
          </FormatShortcutButton>
          <FormatShortcutButton
            title={t("toolbar.increaseDecimalPlaces")}
            disabled={!increaseDecimalShortcut?.enabled}
            onClick={() => increaseDecimalShortcut
              ? onDispatchCommand(increaseDecimalShortcut.command)
              : undefined}
          >
            <DecimalStepIcon direction="up" />
          </FormatShortcutButton>
        </>
      ) : null}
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
            onDispatchCommand({ kind: "setDisplayFormat", displayFormat });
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
            onDispatchCommand({ kind: "setDisplayFormat", displayFormat: nextValue });
            setCustomFormatOpen(false);
          }}
        />
      ) : null}
    </div>
  );
}
