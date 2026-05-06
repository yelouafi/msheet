import { useState } from "react";
import { getResolvedCurrencySymbol } from "./spreadsheet-ui-session";
import {
  AlignIcon,
  BoldIcon,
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
import { useUiStrings } from "./ui-i18n";
import { BorderPicker } from "./toolbar-border-controls";
import { ClearPicker } from "./toolbar-clear-picker";
import { FilterToolbarButton } from "./toolbar-filter-button";
import { MergePicker } from "./toolbar-merge-picker";
import { PasteSpecialPicker } from "./toolbar-paste-special-picker";
import { DisplayFormatControls } from "./toolbar-display-format-controls";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { SettingsModal } from "./toolbar-settings-modal";
import { FontFamilyPicker } from "./toolbar-font-family-picker";
import { FontSizeControls } from "./toolbar-font-size-controls";
import { WrapPicker } from "./toolbar-wrap-picker";
import { useToolbarClipboardCommands } from "./use-toolbar-clipboard-commands";
import { useToolbarBorderStoreBridge } from "./use-toolbar-border-store-bridge";
import { useToolbarClearStoreBridge } from "./use-toolbar-clear-store-bridge";
import { useToolbarClipboardStoreBridge } from "./use-toolbar-clipboard-store-bridge";
import { useToolbarEditingStoreBridge } from "./use-toolbar-editing-store-bridge";
import { useToolbarFilterStoreBridge } from "./use-toolbar-filter-store-bridge";
import { useToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";
import { useToolbarHistoryStoreBridge } from "./use-toolbar-history-store-bridge";
import { useToolbarMergeStoreBridge } from "./use-toolbar-merge-store-bridge";
import { useToolbarSettingsStoreBridge } from "./use-toolbar-settings-store-bridge";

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
