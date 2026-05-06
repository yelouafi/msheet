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
import type { ToolbarBorderStoreBridge } from "./use-toolbar-border-store-bridge";
import type { ToolbarFormattingStoreBridge } from "./use-toolbar-formatting-store-bridge";

interface ToolbarTextStyleSectionProps {
  border: ToolbarBorderStoreBridge;
  conditionalFormatPanelOpen: boolean;
  disabled: boolean;
  formatting: ToolbarFormattingStoreBridge;
  onToggleConditionalFormatPanel: () => void;
}

export function ToolbarTextStyleSection({
  border,
  conditionalFormatPanelOpen,
  disabled,
  formatting,
  onToggleConditionalFormatPanel,
}: ToolbarTextStyleSectionProps) {
  const { t } = useUiStrings();
  const fmt = formatting.activeCellFormat;

  return (
    <>
      <ToolButton title={t("toolbar.bold")} active={!!fmt?.bold} onClick={() => formatting.formatSelectedCells({ bold: !fmt?.bold })}>
        <BoldIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.italic")} active={!!fmt?.italic} onClick={() => formatting.formatSelectedCells({ italic: !fmt?.italic })}>
        <ItalicIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.underline")} active={!!fmt?.underline} onClick={() => formatting.formatSelectedCells({ underline: !fmt?.underline })}>
        <UnderlineIcon />
      </ToolButton>
      <ToolButton title={t("toolbar.strikethrough")} active={!!fmt?.strikethrough} onClick={() => formatting.formatSelectedCells({ strikethrough: !fmt?.strikethrough })}>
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
        customColors={formatting.customColors}
        icon={<TextColorIcon color={fmt?.textColor} />}
        onChange={(textColor) => formatting.formatSelectedCells({ textColor })}
        onRememberCustomColor={formatting.rememberCustomColor}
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
        customColors={formatting.customColors}
        icon={<FillColorIcon color={fmt?.bgColor} />}
        onChange={(bgColor) => formatting.formatSelectedCells({ bgColor })}
        onRememberCustomColor={formatting.rememberCustomColor}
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
