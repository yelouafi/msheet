import {
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import {
  DEFAULT_BORDER_COLOR,
  DEFAULT_BORDER_WIDTH,
  getResolvedCurrencySymbol,
  type BorderLineStyle,
  type BorderPreset,
} from "./spreadsheet-ui-session";
import { BORDER_PRESET_OPTIONS, BORDER_STROKE_OPTIONS } from "./border-options";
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
} from "./icons";
import { ColorPickerButton } from "./ColorPickerButton";
import {
  useUiStrings,
  type UiMessageKey,
} from "./ui-i18n";
import {
  ClearPicker,
  FilterToolbarButton,
  MergePicker,
  PasteSpecialPicker,
} from "./toolbar-command-controls";
import { DisplayFormatControls } from "./toolbar-display-format-controls";
import {
  Separator,
  ToolButton,
  useDismissibleMenu,
} from "./toolbar-primitives";
import { SettingsModal } from "./toolbar-settings-modal";
import {
  FontFamilyPicker,
  FontSizeControls,
  WrapPicker,
} from "./toolbar-text-format-controls";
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
