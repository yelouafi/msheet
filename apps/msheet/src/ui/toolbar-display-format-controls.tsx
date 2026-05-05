import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
  DISPLAY_FORMAT_PERCENT_VALUE,
  formatDisplayFormatPreview,
  getCurrencyDisplayFormatValue,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  isCustomDisplayFormatValue,
  stepDisplayFormatDecimalPlaces,
  type CellData,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ChevronDownIcon } from "./icons";
import { useUiStrings } from "./ui-i18n";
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
  const customPreview = isCustomDisplayFormatValue(value, currencySymbol, locale, dateOrderPreference)
    ? value
    : t("toolbar.displayFormat.typePattern");
  const currencyDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol);
  const currencyRoundedDisplayFormat = getCurrencyDisplayFormatValue(currencySymbol, true);
  const displayFormatMenuSections = getDisplayFormatMenuSections({
    currencySymbol,
    locale,
    dateOrderPreference,
  });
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
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.numberFormatOptions")}
          className="absolute left-0 top-full z-40 mt-1.5 w-[320px] rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
        >
          {displayFormatMenuSections.map((section, sectionIndex) => (
            <div
              key={sectionIndex}
              className={`${sectionIndex > 0 ? "mt-1.5 border-t border-gray-200 pt-1.5" : ""}`}
            >
              {section.map((option) => {
                const selected = option.kind === "custom"
                  ? isCustomDisplayFormatValue(value, currencySymbol, locale, dateOrderPreference)
                  : option.displayFormat === value || (!option.displayFormat && !value);
                const preview = option.kind === "custom"
                  ? customPreview
                  : getDisplayFormatPreview(
                    option,
                    locale,
                    dateOrderPreference,
                    decimalSeparator,
                    thousandsSeparator,
                    functionLanguage,
                  );
                const label = t(option.labelKey);
                return (
                  <button
                    key={`${option.id}-${option.displayFormat ?? "automatic"}`}
                    type="button"
                    role={option.kind === "custom" ? "menuitem" : "menuitemradio"}
                    aria-checked={option.kind === "custom" ? undefined : selected}
                    className="relative grid w-full grid-cols-[minmax(0,1fr)_auto] items-center gap-2.5 rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
                    onClick={() => {
                      if (option.kind === "custom") {
                        setOpen(false);
                        setCustomFormatOpen(true);
                        return;
                      }
                      onChange(option.displayFormat);
                      setOpen(false);
                    }}
                  >
                    {selected ? (
                      <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                        {"\u2713"}
                      </span>
                    ) : null}
                    <span className="truncate text-[14px] text-gray-800">{label}</span>
                    <span className="truncate text-[13px] text-gray-500">{preview}</span>
                  </button>
                );
              })}
            </div>
          ))}
        </div>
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

function CustomDisplayFormatModal({
  initialValue,
  locale,
  functionLanguage,
  dateOrderPreference,
  decimalSeparator,
  thousandsSeparator,
  previewCell,
  previewCellLabel,
  onCancel,
  onSave,
}: {
  initialValue: string;
  locale?: string;
  functionLanguage?: SpreadsheetSettings["functionLanguage"];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  previewCell?: CellData;
  previewCellLabel: string;
  onCancel: () => void;
  onSave: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const dialogId = useId();
  const inputId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [draft, setDraft] = useState(initialValue);

  useEffect(() => {
    setDraft(initialValue);
  }, [initialValue]);

  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onCancel]);

  const handleApply = () => {
    const trimmed = draft.trim();
    onSave(trimmed || undefined);
  };
  const trimmedDraft = draft.trim();
  const previewBaseCell = previewCell && previewCell.input.trim() !== ""
    ? previewCell
    : DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL;
  const previewSourceLabel = previewBaseCell === previewCell ? previewCellLabel : undefined;
  const previewDisplay = formatDisplayFormatPreview(
    previewBaseCell,
    trimmedDraft || (previewBaseCell.format?.displayFormat ?? ""),
    locale,
    dateOrderPreference,
    decimalSeparator,
    thousandsSeparator,
    functionLanguage,
  );

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <form
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("toolbar.customFormat.dialogLabel")}
        className="w-full max-w-[480px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
        onSubmit={(event) => {
          event.preventDefault();
          handleApply();
        }}
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("toolbar.customFormat.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onCancel}
            aria-label={t("toolbar.customFormat.close")}
          >
            {t("toolbar.customFormat.close")}
          </button>
        </div>
        <div className="mt-4 space-y-3">
          <p className="text-[13px] leading-5 text-gray-600">
            {t("toolbar.customFormat.description")}
          </p>
          <label className="block" htmlFor={inputId}>
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("toolbar.customFormat.formatPattern")}
            </span>
            <input
              id={inputId}
              ref={inputRef}
              type="text"
              className="h-[38px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft}
              placeholder="#,##0.00"
              onChange={(event) => setDraft(event.target.value)}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            {t("toolbar.customFormat.examples")} <code>#,##0.00</code>, <code>0.00%</code>, <code>yyyy-mm-dd</code>, <code>[h]:mm:ss</code>
          </p>
          <div className="rounded-xl border border-gray-200 bg-gray-50 px-3 py-2.5">
            <div className="flex items-center justify-between gap-3">
              <span className="text-[12px] font-medium uppercase tracking-[0.08em] text-gray-500">
                {t("toolbar.customFormat.preview")}
              </span>
              <span className="text-[12px] text-gray-500">
                {previewSourceLabel === undefined
                  ? t("toolbar.customFormat.usingSample")
                  : t("toolbar.customFormat.usingCell", {
                    label: previewSourceLabel,
                    input: previewBaseCell.input,
                  })}
              </span>
            </div>
            <div
              data-testid="custom-format-preview"
              className="mt-2 truncate text-[18px] font-medium tracking-tight text-gray-900"
              style={{ color: previewDisplay.color ?? undefined }}
            >
              {previewDisplay.text}
            </div>
          </div>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onCancel}
          >
            {t("toolbar.customFormat.cancel")}
          </button>
          <button
            type="submit"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
          >
            {t("toolbar.customFormat.apply")}
          </button>
        </div>
      </form>
    </div>
  );
}

function DecimalStepIcon({ direction }: { direction: "down" | "up" }) {
  return (
    <span className="flex items-center gap-[1px] text-[14px] leading-none">
      <span className="font-medium tracking-tight">.0</span>
      <span aria-hidden="true" className="text-[11px]">
        {direction === "up" ? "\u2192" : "\u2190"}
      </span>
    </span>
  );
}
