import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  DEFAULT_CUSTOM_FORMAT_PREVIEW_CELL,
  DISPLAY_FORMAT_PERCENT_VALUE,
  MAX_CELL_FONT_SIZE,
  MIN_CELL_FONT_SIZE,
  formatDisplayFormatPreview,
  getCurrencyDisplayFormatValue,
  getDisplayFormatMenuSections,
  getDisplayFormatPreview,
  getDisplayFormatUiLabel,
  getResolvedCurrencySymbol,
  getSpreadsheetSettingsPreview,
  isCustomDisplayFormatValue,
  type SpreadsheetSettings,
  type BorderLineStyle,
  type BorderPreset,
  type CellData,
  type CellWrapStyle,
  normalizeCellFontSize,
  stepDisplayFormatDecimalPlaces,
} from "./spreadsheet-ui-session";
import { BORDER_PRESET_OPTIONS, BORDER_STROKE_OPTIONS } from "./border-options";
import type { DisplayLanguageSetting } from "./display-language";
import { resolveDisplayLanguage } from "./display-language";
import { CELL_TEXT_SIZE } from "./cell-text-layout";
import {
  AlignIcon,
  BoldIcon,
  ChevronDownIcon,
  ConditionalFormatIcon,
  CopyIcon,
  CutIcon,
  FillColorIcon,
  GearIcon,
  ItalicIcon,
  RedoIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
  UndoIcon,
  VerticalAlignIcon,
  WrapStyleIcon,
} from "./icons";
import { ColorPickerButton } from "./ColorPickerButton";
import {
  getResolvedUiLanguageLabel,
  getResolvedUiLanguageName,
  getUiMessage,
  useUiStrings,
  type UiMessageKey,
} from "./ui-i18n";
import { FONT_FAMILY_OPTIONS } from "./font-family-options";
import {
  ClearPicker,
  FilterToolbarButton,
  MergePicker,
  PasteSpecialPicker,
} from "./toolbar-command-controls";
import {
  Separator,
  ToolButton,
  useDismissibleMenu,
} from "./toolbar-primitives";
import { useToolbarClipboardCommands } from "./use-toolbar-clipboard-commands";
import {
  useToolbarBorderStoreBridge,
  useToolbarClearStoreBridge,
  useToolbarClipboardStoreBridge,
  useToolbarEditingStoreBridge,
  useToolbarFilterStoreBridge,
  useToolbarFormattingStoreBridge,
  useToolbarHistoryStoreBridge,
  useToolbarMergeStoreBridge,
  useToolbarSettingsStoreBridge,
} from "./use-toolbar-store-bridge";

type UiTranslator = ReturnType<typeof useUiStrings>["t"];

interface ToolbarProps {
  conditionalFormatPanelOpen: boolean;
  onToggleConditionalFormatPanel: () => void;
}

export function Toolbar({
  conditionalFormatPanelOpen,
  onToggleConditionalFormatPanel,
}: ToolbarProps) {
  const { t } = useUiStrings();
  const { isEditing } = useToolbarEditingStoreBridge();
  const { redo, undo } = useToolbarHistoryStoreBridge();
  const { hasClipboard, pasteSpecial } = useToolbarClipboardStoreBridge();
  const {
    activeCellData,
    activeCellFormat: fmt,
    activeCellLabel,
    currencySymbol,
    customColors,
    currentDisplayFormat,
    currentFontFamily,
    currentFontSize,
    currentWrapStyle,
    dateOrderPreference,
    decimalSeparator,
    formatSelectedCells,
    functionLanguage,
    locale,
    rememberCustomColor,
    thousandsSeparator,
  } = useToolbarFormattingStoreBridge();
  const {
    applyBorderPreset,
    hasSelectionBorders,
    nextBorderColor,
    nextBorderLineStyle,
    nextBorderWidth,
    setNextBorderColor,
    setNextBorderLineStyle,
    setNextBorderWidth,
  } = useToolbarBorderStoreBridge();
  const {
    canMergeAll,
    canMergeHorizontally,
    canMergeVertically,
    hasMerge,
    hasSingleSelectionRange,
    mergeSelectedCells,
    mergeSelectedCellsHorizontally,
    mergeSelectedCellsVertically,
    splitSelectedCells,
  } = useToolbarMergeStoreBridge();
  const {
    canClearFilters,
    canCreateFilter,
    clearRangeFilters,
    createFilterFromSelection,
  } = useToolbarFilterStoreBridge();
  const {
    clearSelectedAll,
    clearSelectedCells,
    clearSelectedFormatting,
  } = useToolbarClearStoreBridge();
  const {
    displayLanguage,
    setDisplayLanguage,
    setSettings,
    settings,
  } = useToolbarSettingsStoreBridge();
  const [settingsOpen, setSettingsOpen] = useState(false);
  const effectiveCurrencySymbol = getResolvedCurrencySymbol(locale, currencySymbol);
  const clipboardCommands = useToolbarClipboardCommands();

  return (
    <div className="flex items-center h-[34px] border-b border-gray-300 bg-gray-50 px-2 gap-1">
      <ToolButton title={`${t("toolbar.undo")} (Ctrl+Z)`} onClick={undo}>
        <UndoIcon />
      </ToolButton>
      <ToolButton title={`${t("toolbar.redo")} (Ctrl+Shift+Z)`} onClick={redo}>
        <RedoIcon />
      </ToolButton>
      <Separator />

      <ToolButton title={t("toolbar.copy")} onClick={clipboardCommands.onCopy} disabled={isEditing}>
        <CopyIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.cut")} onClick={clipboardCommands.onCut} disabled={isEditing}>
        <CutIcon />
      </ToolButton>
      <PasteSpecialPicker
        disabled={isEditing}
        canPasteSpecial={hasClipboard}
        onPaste={clipboardCommands.onPaste}
        onPasteSpecial={pasteSpecial}
      />
      <Separator />

      <DisplayFormatControls
        currencySymbol={effectiveCurrencySymbol}
        locale={locale}
        functionLanguage={functionLanguage}
        dateOrderPreference={dateOrderPreference}
        decimalSeparator={decimalSeparator}
        thousandsSeparator={thousandsSeparator}
        previewCell={activeCellData}
        previewCellLabel={activeCellLabel}
        value={currentDisplayFormat}
        onChange={(displayFormat) => formatSelectedCells({ displayFormat })}
      />
      <FontFamilyPicker
        value={currentFontFamily}
        onChange={(fontFamily) => formatSelectedCells({ fontFamily })}
      />
      <FontSizeControls
        value={currentFontSize}
        onChange={(fontSize) => formatSelectedCells({ fontSize })}
      />
      <Separator />

      <ToolButton title={t("toolbar.bold")} active={!!fmt?.bold} onClick={() => formatSelectedCells({ bold: !fmt?.bold })}>
        <BoldIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.italic")} active={!!fmt?.italic} onClick={() => formatSelectedCells({ italic: !fmt?.italic })}>
        <ItalicIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.underline")} active={!!fmt?.underline} onClick={() => formatSelectedCells({ underline: !fmt?.underline })}>
        <UnderlineIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.strikethrough")} active={!!fmt?.strikethrough} onClick={() => formatSelectedCells({ strikethrough: !fmt?.strikethrough })}>
        <StrikethroughIcon />
      </ToolButton>
      <ColorPickerButton
        title={t("toolbar.textColor")}
        menuLabel={t("toolbar.textColorOptions")}
        getSwatchAriaLabel={(color) => t("toolbar.useTextColor", { color })}
        moreColorsInputLabel={t("toolbar.textColorMoreColors")}
        moreColorsLabel={t("toolbar.moreColors")}
        customColorsLabel={t("toolbar.customColors")}
        resetLabel={t("toolbar.reset")}
        moreColorsInputTestId="text-color-more-input"
        color={fmt?.textColor}
        defaultColor="#000000"
        customColors={customColors}
        icon={<TextColorIcon color={fmt?.textColor} />}
        onChange={(textColor) => formatSelectedCells({ textColor })}
        onRememberCustomColor={rememberCustomColor}
      />
      <ColorPickerButton
        title={t("toolbar.backgroundColor")}
        menuLabel={t("toolbar.backgroundColorOptions")}
        getSwatchAriaLabel={(color) => t("toolbar.useBackgroundColor", { color })}
        moreColorsInputLabel={t("toolbar.backgroundColorMoreColors")}
        moreColorsLabel={t("toolbar.moreColors")}
        customColorsLabel={t("toolbar.customColors")}
        resetLabel={t("toolbar.reset")}
        moreColorsInputTestId="background-color-more-input"
        color={fmt?.bgColor}
        defaultColor="#ffffff"
        customColors={customColors}
        icon={<FillColorIcon color={fmt?.bgColor} />}
        onChange={(bgColor) => formatSelectedCells({ bgColor })}
        onRememberCustomColor={rememberCustomColor}
      />
      <ToolButton
        title={t("toolbar.conditionalFormatting")}
        onClick={onToggleConditionalFormatPanel}
        active={conditionalFormatPanelOpen}
        disabled={isEditing}
      >
        <ConditionalFormatIcon />
      </ToolButton>
      <BorderPicker
        active={hasSelectionBorders}
        color={nextBorderColor}
        width={nextBorderWidth}
        lineStyle={nextBorderLineStyle}
        onColorChange={setNextBorderColor}
        onWidthChange={setNextBorderWidth}
        onLineStyleChange={setNextBorderLineStyle}
        onApply={applyBorderPreset}
      />
      <Separator />

      <ToolButton title={t("toolbar.alignLeft")} active={fmt?.align === "left"} onClick={() => formatSelectedCells({ align: "left" })}>
        <AlignIcon type="left" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignCenter")} active={fmt?.align === "center"} onClick={() => formatSelectedCells({ align: "center" })}>
        <AlignIcon type="center" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignRight")} active={fmt?.align === "right"} onClick={() => formatSelectedCells({ align: "right" })}>
        <AlignIcon type="right" />
      </ToolButton>
      <Separator />
      <ToolButton title={t("toolbar.alignTop")} active={fmt?.verticalAlign === "top"} onClick={() => formatSelectedCells({ verticalAlign: "top" })}>
        <VerticalAlignIcon type="top" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignMiddle")} active={fmt?.verticalAlign === "middle"} onClick={() => formatSelectedCells({ verticalAlign: "middle" })}>
        <VerticalAlignIcon type="middle" />
      </ToolButton>
      <ToolButton title={t("toolbar.alignBottom")} active={fmt?.verticalAlign === "bottom"} onClick={() => formatSelectedCells({ verticalAlign: "bottom" })}>
        <VerticalAlignIcon type="bottom" />
      </ToolButton>
      <Separator />
      <WrapPicker
        value={currentWrapStyle}
        onChange={(wrapStyle) => formatSelectedCells({ wrapStyle })}
      />
      <Separator />

      <MergePicker
        hasMerge={hasMerge}
        hasSingleSelectionRange={hasSingleSelectionRange}
        canMergeAll={canMergeAll}
        canMergeHorizontally={canMergeHorizontally}
        canMergeVertically={canMergeVertically}
        onMergeAll={mergeSelectedCells}
        onMergeHorizontally={mergeSelectedCellsHorizontally}
        onMergeVertically={mergeSelectedCellsVertically}
        onSplit={splitSelectedCells}
      />
      <FilterToolbarButton
        disabled={isEditing}
        active={canClearFilters}
        canCreateFilter={canCreateFilter}
        canClearFilters={canClearFilters}
        onCreateFilter={createFilterFromSelection}
        onClearFilters={clearRangeFilters}
      />
      <Separator />

      <ClearPicker
        onClearContent={clearSelectedCells}
        onClearFormatting={clearSelectedFormatting}
        onClearAll={clearSelectedAll}
      />
      <Separator />
      <ToolButton title={t("toolbar.settings")} onClick={() => setSettingsOpen(true)}>
        <GearIcon />
      </ToolButton>
      {settingsOpen ? (
        <SettingsModal
          initialSettings={settings}
          initialDisplayLanguage={displayLanguage}
          onCancel={() => setSettingsOpen(false)}
          onSave={(nextSettings, nextDisplayLanguage) => {
            setSettings(nextSettings);
            setDisplayLanguage(nextDisplayLanguage);
            setSettingsOpen(false);
          }}
        />
      ) : null}
    </div>
  );
}

const DATE_ORDER_OPTIONS: Array<{ value: SpreadsheetSettings["dateOrderPreference"]; label: string }> = [
  { value: "dmy", label: "DMY" },
  { value: "mdy", label: "MDY" },
];

const LOCALE_OPTIONS: readonly SpreadsheetSettings["locale"][] = ["en-US", "fr-FR"];
const FUNCTION_LANGUAGE_OPTIONS: readonly SpreadsheetSettings["functionLanguage"][] = ["", "en", "fr"];
const DISPLAY_LANGUAGE_OPTIONS: readonly DisplayLanguageSetting[] = ["", "en", "fr"];

function DisplayFormatControls({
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

function FormatShortcutButton({
  children,
  title,
  active,
  onClick,
  disabled,
}: {
  children: React.ReactNode;
  title: string;
  active?: boolean;
  onClick: () => void;
  disabled?: boolean;
}) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      onClick={onClick}
      disabled={disabled}
      className={`flex h-[28px] min-w-[30px] items-center justify-center rounded-md px-2 text-[18px] text-gray-700 transition-colors ${
        disabled
          ? "cursor-not-allowed text-gray-300"
          : active
          ? "bg-gray-200"
          : "hover:bg-gray-200 active:bg-gray-300"
      }`}
    >
      {children}
    </button>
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

function SettingsModal({
  initialSettings,
  initialDisplayLanguage,
  onCancel,
  onSave,
}: {
  initialSettings: SpreadsheetSettings;
  initialDisplayLanguage: DisplayLanguageSetting;
  onCancel: () => void;
  onSave: (settings: SpreadsheetSettings, displayLanguage: DisplayLanguageSetting) => void;
}) {
  const dialogId = useId();
  const [draft, setDraft] = useState<SpreadsheetSettings>(initialSettings);
  const [draftDisplayLanguage, setDraftDisplayLanguage] = useState<DisplayLanguageSetting>(initialDisplayLanguage);

  useEffect(() => {
    setDraft(initialSettings);
  }, [initialSettings]);

  useEffect(() => {
    setDraftDisplayLanguage(initialDisplayLanguage);
  }, [initialDisplayLanguage]);

  useEffect(() => {
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") onCancel();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
    };
  }, [onCancel]);

  const uiLanguage = resolveDisplayLanguage({ displayLanguage: draftDisplayLanguage });
  const settingsPreview = getSpreadsheetSettingsPreview(draft);
  const localeOptions = LOCALE_OPTIONS.map((value) => ({
    value,
    label: getUiMessage(
      uiLanguage,
      value === "fr-FR" ? "language.frenchFrance" : "language.englishUnitedStates",
    ),
  }));
  const functionLanguageOptions = FUNCTION_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: value === ""
      ? getUiMessage(uiLanguage, "common.autoCurrent", {
        value: getResolvedUiLanguageName(uiLanguage, settingsPreview.resolvedFunctionLanguage),
      })
      : getResolvedUiLanguageName(uiLanguage, value),
  }));
  const displayLanguageOptions = DISPLAY_LANGUAGE_OPTIONS.map((value) => ({
    value,
    label: getResolvedUiLanguageLabel(uiLanguage, value),
  }));
  const formatSeparatorLabel = (value: string) => {
    if (value === "") return getUiMessage(uiLanguage, "common.none");
    if (/^\s+$/.test(value)) return getUiMessage(uiLanguage, "common.space");
    return `"${value}"`;
  };
  const t = (key: Parameters<typeof getUiMessage>[1], values?: Record<string, string | number>) =>
    getUiMessage(uiLanguage, key, values);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/30 p-4"
      onMouseDown={(event) => {
        if (event.target === event.currentTarget) onCancel();
      }}
    >
      <div
        id={dialogId}
        role="dialog"
        aria-modal="true"
        aria-label={t("settings.dialogLabel")}
        className="w-full max-w-[420px] rounded-2xl border border-gray-200 bg-white p-5 shadow-[0_24px_64px_rgba(15,23,42,0.24)]"
      >
        <div className="flex items-center justify-between">
          <h2 className="text-[18px] font-semibold text-gray-900">{t("settings.title")}</h2>
          <button
            type="button"
            className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
            onClick={onCancel}
            aria-label={t("settings.close")}
          >
            {t("settings.close")}
          </button>
        </div>
        <div className="mt-4 space-y-4">
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.locale")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.locale}
              onChange={(event) => setDraft((current) => ({
                ...current,
                locale: event.target.value,
              }))}
            >
              {localeOptions.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.displayLanguage")}
            </span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draftDisplayLanguage}
              onChange={(event) => setDraftDisplayLanguage(event.target.value as DisplayLanguageSetting)}
            >
              {displayLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.functionLanguage")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.functionLanguage}
              onChange={(event) => setDraft((current) => ({
                ...current,
                functionLanguage: event.target.value as SpreadsheetSettings["functionLanguage"],
              }))}
            >
              {functionLanguageOptions.map((option) => (
                <option key={option.value || "auto"} value={option.value}>
                  {option.label}
                </option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.defaultCurrency")}</span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.currencySymbol}
              placeholder={settingsPreview.defaultCurrencySymbol}
              onChange={(event) => setDraft((current) => ({
                ...current,
                currencySymbol: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">{t("settings.dateOrder")}</span>
            <select
              className="h-[36px] w-full rounded-lg border border-gray-300 bg-white px-3 text-[14px] text-gray-800"
              value={draft.dateOrderPreference}
              onChange={(event) => setDraft((current) => ({
                ...current,
                dateOrderPreference: event.target.value as SpreadsheetSettings["dateOrderPreference"],
              }))}
            >
              <option value="browser">{t("common.autoCurrent", { value: settingsPreview.resolvedDateOrder })}</option>
              {DATE_ORDER_OPTIONS.map((option) => (
                <option key={option.value} value={option.value}>{option.label}</option>
              ))}
            </select>
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.decimalSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.decimalSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(settingsPreview.resolvedSeparators.decimalSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                decimalSeparator: event.target.value,
              }))}
            />
          </label>
          <label className="block">
            <span className="mb-1 block text-[13px] font-medium text-gray-700">
              {t("settings.thousandsSeparator")}
            </span>
            <input
              type="text"
              className="h-[36px] w-full rounded-lg border border-gray-300 px-3 text-[14px] text-gray-800"
              value={draft.thousandsSeparator}
              placeholder={t("common.autoCurrent", {
                value: formatSeparatorLabel(settingsPreview.resolvedSeparators.thousandsSeparator),
              })}
              onChange={(event) => setDraft((current) => ({
                ...current,
                thousandsSeparator: event.target.value,
              }))}
            />
          </label>
          <p className="text-[12px] text-gray-500">
            {t("settings.separatorDefaultsHint")}
          </p>
        </div>
        <div className="mt-5 flex justify-end gap-2">
          <button
            type="button"
            className="rounded-lg border border-gray-300 px-3 py-2 text-[13px] text-gray-700 hover:bg-gray-50"
            onClick={onCancel}
          >
            {t("settings.cancel")}
          </button>
          <button
            type="button"
            className="rounded-lg bg-blue-600 px-3 py-2 text-[13px] font-medium text-white hover:bg-blue-700"
            onClick={() => onSave(draft, draftDisplayLanguage)}
          >
            {t("settings.apply")}
          </button>
        </div>
      </div>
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

function getFontFamilyLabel(value: string | undefined, t: UiTranslator): string {
  if (!value) return t("toolbar.fontFamily.default");
  return FONT_FAMILY_OPTIONS.find((option) => option.value === value)?.label ?? t("toolbar.fontFamily.custom");
}

function toFormatFontSizeValue(fontSize: number | undefined): number | undefined {
  const normalized = normalizeCellFontSize(fontSize);
  if (normalized === undefined) return undefined;
  return normalized === CELL_TEXT_SIZE ? undefined : normalized;
}

function FontFamilyPicker({
  value,
  onChange,
}: {
  value: string | undefined;
  onChange: (value: string | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options = value && !FONT_FAMILY_OPTIONS.some((option) => option.value === value)
    ? [{ label: t("toolbar.fontFamily.custom"), value }, ...FONT_FAMILY_OPTIONS]
    : FONT_FAMILY_OPTIONS;
  const currentLabel = getFontFamilyLabel(value, t);
  useDismissibleMenu(open, rootRef, setOpen);

  useEffect(() => {
    if (!open) return;

    requestAnimationFrame(() => {
      const selected = menuRef.current?.querySelector<HTMLElement>(
        '[role="menuitemradio"][aria-checked="true"]',
      );
      if (selected && typeof selected.scrollIntoView === "function") {
        selected.scrollIntoView({ block: "nearest" });
      }
    });
  }, [open]);

  return (
    <div ref={rootRef} className="relative">
      <button
        type="button"
        data-testid="font-family-button"
        title={t("toolbar.fontFamily.label")}
        className={`flex h-[28px] min-w-[132px] max-w-[168px] items-center justify-between gap-2 rounded-md border border-gray-300 bg-white px-3 text-[13px] text-gray-700 transition-colors ${
          open
            ? "bg-gray-100"
            : "hover:bg-gray-50 active:bg-gray-100"
        }`}
        onClick={() => setOpen((next) => !next)}
        aria-label={t("toolbar.fontFamily.current", { label: currentLabel })}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <span
          className="truncate"
          style={value ? { fontFamily: value } : undefined}
        >
          {currentLabel}
        </span>
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={t("toolbar.fontFamily.options")}
          className="absolute left-0 top-full z-40 mt-1.5 max-h-[min(70vh,560px)] w-[260px] overflow-y-auto overscroll-contain rounded-xl border border-gray-200 bg-white p-1.5 shadow-[0_16px_40px_rgba(15,23,42,0.16)]"
        >
          <button
            type="button"
            role="menuitemradio"
            aria-label={t("toolbar.fontFamily.option", { label: t("toolbar.fontFamily.default") })}
            aria-checked={!value}
            className="relative grid w-full grid-cols-[minmax(0,1fr)] items-center rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
            onClick={() => {
              onChange(undefined);
              setOpen(false);
            }}
          >
            {!value ? (
              <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                {"\u2713"}
              </span>
            ) : null}
            <span className="truncate text-[14px] text-gray-800">{t("toolbar.fontFamily.default")}</span>
          </button>
          <div className="mt-1.5 border-t border-gray-200 pt-1.5">
            {options.map((option) => {
              const selected = option.value === value;
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitemradio"
                  aria-label={t("toolbar.fontFamily.option", { label: option.label })}
                  aria-checked={selected}
                  className="relative grid w-full grid-cols-[minmax(0,1fr)] items-center rounded-lg py-2 pl-5 pr-2.5 text-left hover:bg-gray-100"
                  onClick={() => {
                    onChange(option.value);
                    setOpen(false);
                  }}
                >
                  {selected ? (
                    <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[14px] text-blue-600" aria-hidden="true">
                      {"\u2713"}
                    </span>
                  ) : null}
                  <span
                    className="truncate text-[14px] text-gray-800"
                    style={{ fontFamily: option.value }}
                  >
                    {option.label}
                  </span>
                </button>
              );
            })}
          </div>
        </div>
      ) : null}
    </div>
  );
}

function FontSizeControls({
  value,
  onChange,
}: {
  value: number;
  onChange: (value: number | undefined) => void;
}) {
  const { t } = useUiStrings();
  const [draft, setDraft] = useState(String(value));

  useEffect(() => {
    setDraft(String(value));
  }, [value]);

  const commitDraft = () => {
    const normalized = normalizeCellFontSize(Number.parseInt(draft, 10));
    if (normalized === undefined) {
      setDraft(String(value));
      return;
    }
    onChange(toFormatFontSizeValue(normalized));
  };

  const decrement = () => {
    onChange(toFormatFontSizeValue(value - 1));
  };

  const increment = () => {
    onChange(toFormatFontSizeValue(value + 1));
  };

  return (
    <div className="flex items-center gap-1">
      <FormatShortcutButton
        title={t("toolbar.fontSize.decrease")}
        onClick={decrement}
        disabled={value <= MIN_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">-</span>
      </FormatShortcutButton>
      <input
        aria-label={t("toolbar.fontSize.label")}
        title={t("toolbar.fontSize.label")}
        inputMode="numeric"
        className="h-[28px] w-[44px] rounded-md border border-gray-300 bg-white px-1 text-center text-[13px] text-gray-700 outline-none transition-colors focus:border-blue-500 focus:ring-1 focus:ring-blue-500"
        value={draft}
        onChange={(event) => {
          const next = event.target.value.replace(/[^\d]/g, "");
          setDraft(next);
        }}
        onBlur={commitDraft}
        onKeyDown={(event) => {
          if (event.key === "Enter") {
            commitDraft();
            event.currentTarget.blur();
          } else if (event.key === "Escape") {
            setDraft(String(value));
            event.currentTarget.blur();
          }
        }}
      />
      <FormatShortcutButton
        title={t("toolbar.fontSize.increase")}
        onClick={increment}
        disabled={value >= MAX_CELL_FONT_SIZE}
      >
        <span className="text-[20px] leading-none">+</span>
      </FormatShortcutButton>
    </div>
  );
}

function WrapPicker({
  value,
  onChange,
}: {
  value: CellWrapStyle;
  onChange: (value: CellWrapStyle) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();
  const options: Array<{ value: CellWrapStyle; label: string }> = [
    { value: "overflow", label: t("toolbar.textWrapping.overflow") },
    { value: "wrap", label: t("toolbar.textWrapping.wrap") },
    { value: "clip", label: t("toolbar.textWrapping.clip") },
  ];
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          value !== "overflow" ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((next) => !next)}
        title={t("toolbar.textWrapping.label")}
        aria-label={t("toolbar.textWrapping.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <WrapStyleIcon value={value} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.textWrapping.options")}
          className="absolute left-0 top-full z-40 mt-1.5 w-[220px] rounded-lg border border-gray-300 bg-white p-2 shadow-lg"
        >
          {options.map((option) => {
            const selected = option.value === value;
            return (
              <button
                key={option.value}
                type="button"
                role="menuitemradio"
                aria-checked={selected}
                className="relative flex w-full items-center gap-3 rounded-md py-2 pl-5 pr-3 text-left text-[13px] hover:bg-gray-100"
                onClick={() => {
                  onChange(option.value);
                  setOpen(false);
                }}
              >
                {selected ? (
                  <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[13px] text-blue-600" aria-hidden="true">
                    {"\u2713"}
                  </span>
                ) : null}
                <span className="shrink-0">
                  <WrapStyleIcon value={option.value} />
                </span>
                <span className="whitespace-nowrap">{option.label}</span>
              </button>
            );
          })}
        </div>
      ) : null}
    </div>
  );
}

const BORDER_PRESET_LABEL_KEYS: Record<BorderPreset, UiMessageKey> = {
  all: "toolbar.border.all",
  inner: "toolbar.border.inner",
  horizontal: "toolbar.border.horizontal",
  vertical: "toolbar.border.vertical",
  outer: "toolbar.border.outer",
  left: "toolbar.border.left",
  top: "toolbar.border.top",
  bottom: "toolbar.border.bottom",
  right: "toolbar.border.right",
  none: "toolbar.border.none",
};

const BORDER_STROKE_LABEL_KEYS: Record<string, UiMessageKey> = {
  thin: "toolbar.borderStroke.thin",
  medium: "toolbar.borderStroke.medium",
  thick: "toolbar.borderStroke.thick",
  dotted: "toolbar.borderStroke.dotted",
  dashed: "toolbar.borderStroke.dashed",
  double: "toolbar.borderStroke.double",
};

function BorderPicker({
  active,
  color,
  width,
  lineStyle,
  onColorChange,
  onWidthChange,
  onLineStyleChange,
  onApply,
}: {
  active: boolean;
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  onColorChange: (color: string) => void;
  onWidthChange: (width: number) => void;
  onLineStyleChange: (lineStyle: BorderLineStyle) => void;
  onApply: (preset: BorderPreset) => void;
}) {
  const { t } = useUiStrings();
  const [open, setOpen] = useState(false);
  const [strokeMenuOpen, setStrokeMenuOpen] = useState(false);
  const rootRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useEffect(() => {
    if (!open) setStrokeMenuOpen(false);
  }, [open]);
  useDismissibleMenu(open, rootRef, setOpen);

  return (
    <div ref={rootRef} className="relative">
      <button
        className={`px-2 py-1 text-[13px] rounded min-w-[28px] h-[26px] flex items-center justify-center gap-1 hover:bg-gray-200 active:bg-gray-300 ${
          active ? "bg-gray-200" : ""
        }`}
        onClick={() => setOpen((value) => !value)}
        title={t("toolbar.borders.label")}
        aria-label={t("toolbar.borders.label")}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={menuId}
      >
        <BorderButtonIcon color={color} width={width} />
        <ChevronDownIcon />
      </button>
      {open ? (
        <div
          id={menuId}
          role="menu"
          aria-label={t("toolbar.borders.options")}
          className="absolute left-0 top-full z-40 mt-1 flex min-w-[228px] gap-2 rounded-lg border border-gray-300 bg-white p-2 shadow-lg"
        >
          <div className="grid grid-cols-5 gap-1">
            {BORDER_PRESET_OPTIONS.map((option) => {
              const label = t(BORDER_PRESET_LABEL_KEYS[option.value]);
              return (
                <button
                  key={option.value}
                  type="button"
                  role="menuitem"
                  aria-label={label}
                  title={label}
                  className="flex h-8 w-8 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
                  onClick={() => {
                    onApply(option.value);
                    setStrokeMenuOpen(false);
                    setOpen(false);
                  }}
                >
                  <BorderPresetIcon preset={option.value} color={color} width={width} />
                </button>
              );
            })}
          </div>
          <div className="w-px self-stretch bg-gray-200" />
          <div className="flex flex-col gap-1">
            <label
              className="relative flex h-8 w-10 cursor-pointer items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
              title={t("toolbar.borders.color")}
            >
              <BorderColorControlIcon color={color} />
              <input
                aria-label={t("toolbar.borders.color")}
                type="color"
                className="absolute inset-0 h-full w-full cursor-pointer opacity-0"
                value={color}
                onChange={(e) => onColorChange(e.target.value)}
              />
            </label>
            <div className="relative">
              <button
                type="button"
                className="flex h-8 w-10 items-center justify-center rounded-md text-gray-700 hover:bg-gray-100"
                title={t("toolbar.borders.thickness")}
                aria-label={t("toolbar.borders.thickness")}
                aria-haspopup="menu"
                aria-expanded={strokeMenuOpen}
                onClick={() => setStrokeMenuOpen((value) => !value)}
              >
                <div className="flex items-center gap-0.5">
                  <BorderThicknessIcon width={width} lineStyle={lineStyle} color={color} />
                  <ChevronDownIcon />
                </div>
              </button>
              {strokeMenuOpen ? (
                <div
                  role="menu"
                  aria-label={t("toolbar.borders.thicknessOptions")}
                  className="absolute right-0 top-full z-10 mt-1 w-[118px] rounded-md border border-gray-300 bg-white py-1 shadow-lg"
                >
                  {BORDER_STROKE_OPTIONS.map((option) => {
                    const selected = option.width === width && option.lineStyle === lineStyle;
                    return (
                      <button
                        key={option.value}
                        type="button"
                        role="menuitemradio"
                        aria-checked={selected}
                        aria-label={t(BORDER_STROKE_LABEL_KEYS[option.value])}
                        className="relative flex w-full items-center py-1.5 pl-5 pr-3 text-left text-[12px] text-gray-700 hover:bg-gray-100"
                        onClick={() => {
                          onWidthChange(option.width);
                          onLineStyleChange(option.lineStyle);
                          setStrokeMenuOpen(false);
                        }}
                      >
                        {selected ? (
                          <span className="absolute left-1.5 top-1/2 -translate-y-1/2 text-[12px] text-blue-600" aria-hidden="true">
                            {"\u2713"}
                          </span>
                        ) : null}
                        <BorderStrokePreview
                          color="#111827"
                          width={option.width}
                          lineStyle={option.lineStyle}
                          className="w-full"
                        />
                      </button>
                    );
                  })}
                </div>
              ) : null}
            </div>
          </div>
        </div>
      ) : null}
    </div>
  );
}

function BorderButtonIcon({
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
}: {
  color?: string;
  width?: number;
}) {
  return <BorderPresetIcon preset="all" color={color} width={width} size={14} />;
}

function BorderColorControlIcon({ color }: { color: string }) {
  return (
    <span className="relative flex h-5 w-5 items-center justify-center">
      <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
        <path
          d="M9.9 2.3 11.7 4.1 5 10.8 3.1 11 3.3 9.1 9.9 2.3Z"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.1"
          strokeLinejoin="round"
        />
        <path d="M8.9 3.3 10.7 5.1" fill="none" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
      </svg>
      <span
        className="absolute bottom-0 h-[2.5px] w-4 rounded-full"
        style={{ backgroundColor: color }}
      />
    </span>
  );
}

function BorderStrokePreview({
  color,
  width,
  lineStyle,
  className = "",
}: {
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
  className?: string;
}) {
  const stroke = `${width}px ${lineStyle} ${color}`;

  return (
    <span className={`relative block h-4 ${className}`.trim()}>
      <span
        className="absolute left-0 right-0 top-1/2 -translate-y-1/2"
        style={{ borderTop: stroke }}
      />
    </span>
  );
}

function BorderThicknessIcon({
  width,
  lineStyle,
  color,
}: {
  width: number;
  lineStyle: BorderLineStyle;
  color: string;
}) {
  return (
    <span className="flex h-4 w-4 items-center">
      <BorderStrokePreview color={color} width={width} lineStyle={lineStyle} className="w-4" />
    </span>
  );
}

function BorderPresetIcon({
  preset,
  color = DEFAULT_BORDER_COLOR,
  width = DEFAULT_BORDER_WIDTH,
  size = 18,
}: {
  preset: BorderPreset;
  color?: string;
  width?: number;
  size?: number;
}) {
  const stroke = color;
  const strokeWidth = Math.min(width * 0.65 + 0.45, 2.4);
  const guideStroke = "#cbd5e1";

  const activeOuter = (
    <rect
      x="2.5"
      y="2.5"
      width="13"
      height="13"
      rx="1"
      fill="none"
      stroke={stroke}
      strokeWidth={strokeWidth}
      strokeLinejoin="round"
    />
  );
  const activeVertical = (
    <path d="M9 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );
  const activeHorizontal = (
    <path d="M3 9h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
  );

  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 18 18"
      aria-hidden="true"
      className="shrink-0"
    >
      <rect
        x="2.5"
        y="2.5"
        width="13"
        height="13"
        rx="1"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      <path
        d="M9 3v12M3 9h12"
        fill="none"
        stroke={guideStroke}
        strokeWidth="1"
        strokeDasharray="1.3 1.3"
        strokeLinecap="round"
      />
      {preset === "all" ? activeOuter : null}
      {preset === "all" ? activeVertical : null}
      {preset === "all" ? activeHorizontal : null}
      {preset === "inner" ? activeVertical : null}
      {preset === "inner" ? activeHorizontal : null}
      {preset === "horizontal" ? activeHorizontal : null}
      {preset === "vertical" ? activeVertical : null}
      {preset === "outer" ? activeOuter : null}
      {preset === "left" ? (
        <path d="M3 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "top" ? (
        <path d="M3 3h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "bottom" ? (
        <path d="M3 15h12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
      {preset === "right" ? (
        <path d="M15 3v12" stroke={stroke} strokeWidth={strokeWidth} strokeLinecap="round" />
      ) : null}
    </svg>
  );
}
