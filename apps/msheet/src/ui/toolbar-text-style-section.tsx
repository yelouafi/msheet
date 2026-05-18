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
import type { ToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";

interface ToolbarTextStyleSectionProps {
  conditionalFormatPanelOpen: boolean;
  disabled: boolean;
  formatting: ToolbarFormattingStoreBridge;
  onToggleConditionalFormatPanel: () => void;
}

export function ToolbarTextStyleSection({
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

  return (
    <>
      <ToolButton title={t("toolbar.bold")} active={!!fmt?.bold} onClick={() => formattingModel.formatSelectedCells({ bold: !fmt?.bold })}>
        <BoldIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.italic")} active={!!fmt?.italic} onClick={() => formattingModel.formatSelectedCells({ italic: !fmt?.italic })}>
        <ItalicIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.underline")} active={!!fmt?.underline} onClick={() => formattingModel.formatSelectedCells({ underline: !fmt?.underline })}>
        <UnderlineIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.strikethrough")} active={!!fmt?.strikethrough} onClick={() => formattingModel.formatSelectedCells({ strikethrough: !fmt?.strikethrough })}>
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
        customColors={formattingModel.customColors}
        icon={<TextColorIcon color={fmt?.textColor} />}
        onChange={(textColor) => formattingModel.formatSelectedCells({ textColor })}
        onRememberCustomColor={formattingModel.rememberCustomColor}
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
        onChange={(bgColor) => formattingModel.formatSelectedCells({ bgColor })}
        onRememberCustomColor={formattingModel.rememberCustomColor}
      />
      <ToolButton
        title={t("toolbar.conditionalFormatting")}
        onClick={onToggleConditionalFormatPanel}
        active={conditionalFormatPanelOpen}
        disabled={disabled}
      >
        <ConditionalFormatIcon />
      </ToolButton>
      <BorderPicker
        active={border.hasSelectionBorders}
        color={border.nextBorderColor}
        width={border.nextBorderWidth}
        lineStyle={border.nextBorderLineStyle}
        onColorChange={border.setNextBorderColor}
        onWidthChange={border.setNextBorderWidth}
        onLineStyleChange={border.setNextBorderLineStyle}
        onApply={border.applyBorderPreset}
      />
      <Separator />
    </>
  );
}
