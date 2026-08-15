import { ColorPickerButton } from "./ColorPickerButton";
import {
  BoldIcon,
  ConditionalFormatIcon,
  FillColorIcon,
  ItalicIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
} from "./icons";
import { BorderPicker } from "./toolbar-border-controls";
import {
  Separator,
  ToolButton,
} from "./toolbar-primitives";
import { useUiStrings } from "./ui-i18n";
import type { ToolbarFormattingModel } from "./use-toolbar-formatting-model";
import { getSpreadsheetSemanticCommandId } from "./spreadsheet-command-ids";

interface ToolbarTextStyleSectionProps {
  compact?: boolean;
  conditionalFormatPanelOpen: boolean;
  disabled: boolean;
  formatting: ToolbarFormattingModel;
  onToggleConditionalFormatPanel: () => void;
}

export function ToolbarTextStyleSection({
  compact = false,
  conditionalFormatPanelOpen,
  disabled,
  formatting,
  onToggleConditionalFormatPanel,
}: ToolbarTextStyleSectionProps) {
  const { t } = useUiStrings();
  const formattingModel = {
    ...formatting.viewModel.formatting,
    ...formatting.actions.formatting,
  };
  const border = {
    ...formatting.viewModel.border,
    ...formatting.actions.border,
  };
  const fmt = formattingModel.activeCellFormat;
  const textStyles = new Map(
    formattingModel.textStyles.map((option) => [option.style, option]),
  );
  const bold = textStyles.get("bold");
  const italic = textStyles.get("italic");
  const underline = textStyles.get("underline");
  const strikethrough = textStyles.get("strikethrough");
  const rememberCustomColor = (color: string) => {
    formattingModel.dispatchCustomColorCommand(
      formattingModel.createRememberCustomColorCommand(color),
    );
  };

  return (
    <>
      <ToolButton
        title={t("toolbar.bold")}
        commandId={bold ? getSpreadsheetSemanticCommandId(bold.command) : undefined}
        active={bold?.active}
        disabled={!bold?.enabled}
        onClick={() => bold ? formattingModel.dispatchCommand(bold.command) : undefined}
      >
        <BoldIcon />
      </ToolButton>
      <ToolButton
        title={t("toolbar.italic")}
        commandId={italic ? getSpreadsheetSemanticCommandId(italic.command) : undefined}
        active={italic?.active}
        disabled={!italic?.enabled}
        onClick={() => italic ? formattingModel.dispatchCommand(italic.command) : undefined}
      >
        <ItalicIcon />
      </ToolButton>
      <ToolButton
        title={t("toolbar.underline")}
        commandId={underline ? getSpreadsheetSemanticCommandId(underline.command) : undefined}
        active={underline?.active}
        disabled={!underline?.enabled}
        onClick={() => underline ? formattingModel.dispatchCommand(underline.command) : undefined}
      >
        <UnderlineIcon />
      </ToolButton>
      {!compact ? (
        <ToolButton
          title={t("toolbar.strikethrough")}
          commandId={strikethrough ? getSpreadsheetSemanticCommandId(strikethrough.command) : undefined}
          active={strikethrough?.active}
          disabled={!strikethrough?.enabled}
          onClick={() => strikethrough ? formattingModel.dispatchCommand(strikethrough.command) : undefined}
        >
          <StrikethroughIcon />
        </ToolButton>
      ) : null}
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
        customColors={formattingModel.customColors}
        icon={<TextColorIcon color={fmt?.textColor} />}
        onChange={(color) => formattingModel.dispatchCommand({ kind: "setTextColor", color })}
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
        customColors={formattingModel.customColors}
        icon={<FillColorIcon color={fmt?.bgColor} />}
        onChange={(color) => formattingModel.dispatchCommand({ kind: "setBackgroundColor", color })}
        onRememberCustomColor={rememberCustomColor}
      />
      {!compact ? (
        <ToolButton
          title={t("toolbar.conditionalFormatting")}
          commandId="conditional-formatting"
          onClick={onToggleConditionalFormatPanel}
          active={conditionalFormatPanelOpen}
          disabled={disabled}
        >
          <ConditionalFormatIcon />
        </ToolButton>
      ) : null}
      <BorderPicker
        active={border.hasSelectionBorders}
        color={border.nextBorderColor}
        width={border.nextBorderWidth}
        lineStyle={border.nextBorderLineStyle}
        onColorChange={(color) => border.dispatchCommand({ kind: "setNextBorderColor", color })}
        onWidthChange={(width) => border.dispatchCommand({ kind: "setNextBorderWidth", width })}
        onLineStyleChange={(lineStyle) =>
          border.dispatchCommand({ kind: "setNextBorderLineStyle", lineStyle })}
        onApply={(preset) => border.dispatchCommand({ kind: "applyBorderPreset", preset })}
      />
      <Separator />
    </>
  );
}
