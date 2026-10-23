import type { Dispatch, ReactNode, SetStateAction } from "react";
import {
  getWorkbookFontSizeSteps,
  getWorkbookFormatOptionsReadModel,
  stepWorkbookFontSize,
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ColorPicker } from "./controls/ColorPicker";
import { NumberFormatPicker } from "./controls/NumberFormatPicker";
import { AlignmentButtons } from "./controls/AlignmentButtons";
import { FontFamilyPicker } from "./controls/FontFamilyPicker";
import { FontSizeInput } from "./controls/FontSizeInput";
import { WrapPicker } from "./controls/WrapPicker";
import {
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
} from "./conditional-format-style-model";
import {
  BoldIcon,
  FillColorIcon,
  ItalicIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
} from "./icons";
import {useUiStrings} from "./kit/ui-language";
import { ToolButton } from "./toolbar-primitives";

interface ConditionalFormatRegularStyleToolbarProps {
  currencySymbol: string;
  customColors: readonly string[];
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  displayFormat: string | undefined;
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  horizontalAlign: CellFormat["align"] | undefined;
  locale: string | undefined;
  styleBold: boolean;
  styleItalic: boolean;
  styleStrikethrough: boolean;
  styleUnderline: boolean;
  textColor: string | undefined;
  thousandsSeparator: string;
  verticalAlign: CellFormat["verticalAlign"] | undefined;
  wrapStyle: CellWrapStyle | undefined;
  clearReferenceTarget: () => void;
  onRememberCustomColor: (color: string) => void;
  setDisplayFormat: (value: string | undefined) => void;
  setFillColor: (value: string | undefined) => void;
  setFontFamily: (value: string | undefined) => void;
  setFontSize: (value: number | undefined) => void;
  setStyleBold: Dispatch<SetStateAction<boolean>>;
  setStyleItalic: Dispatch<SetStateAction<boolean>>;
  setStyleStrikethrough: Dispatch<SetStateAction<boolean>>;
  setStyleUnderline: Dispatch<SetStateAction<boolean>>;
  setTextColor: (value: string | undefined) => void;
  setWrapStyle: (value: CellWrapStyle | undefined) => void;
  toggleHorizontalAlign: (align: NonNullable<CellFormat["align"]>) => void;
  toggleVerticalAlign: (align: NonNullable<CellFormat["verticalAlign"]>) => void;
}

export function ConditionalFormatRegularStyleToolbar({
  currencySymbol,
  customColors,
  dateOrderPreference,
  decimalSeparator,
  displayFormat,
  fillColor,
  fontFamily,
  fontSize,
  functionLanguage,
  horizontalAlign,
  locale,
  styleBold,
  styleItalic,
  styleStrikethrough,
  styleUnderline,
  textColor,
  thousandsSeparator,
  verticalAlign,
  wrapStyle,
  clearReferenceTarget,
  onRememberCustomColor,
  setDisplayFormat,
  setFillColor,
  setFontFamily,
  setFontSize,
  setStyleBold,
  setStyleItalic,
  setStyleStrikethrough,
  setStyleUnderline,
  setTextColor,
  setWrapStyle,
  toggleHorizontalAlign,
  toggleVerticalAlign,
}: ConditionalFormatRegularStyleToolbarProps) {
  const { t } = useUiStrings();

  const fontSizeRules = getWorkbookFormatOptionsReadModel({locale, decimalSeparator, thousandsSeparator}).fontSize;
  const styleButton = (title: string, active: boolean, toggle: Dispatch<SetStateAction<boolean>>, icon: ReactNode) =>
    <ToolButton title={title} active={active} onClick={() => toggle((value) => !value)}>{icon}</ToolButton>;

  return (
    <div
      className="space-y-2"
      role="toolbar"
      aria-label={t("conditionalFormat.formatToolbar")}
      onFocus={clearReferenceTarget}
    >
      <div className="flex min-w-0 flex-wrap items-center gap-1">
        <NumberFormatPicker
          testId="conditional-format-display-format-button"
          value={displayFormat}
          currencySymbol={currencySymbol}
          locale={locale}
          functionLanguage={functionLanguage}
          dateOrderPreference={dateOrderPreference}
          decimalSeparator={decimalSeparator}
          thousandsSeparator={thousandsSeparator}
          onChange={setDisplayFormat}
        />
        <FontFamilyPicker className="w-24" value={fontFamily} onChange={setFontFamily} />
        <FontSizeInput value={fontSize ?? fontSizeRules.default} defaultSize={fontSizeRules.default} decimalSeparator={fontSizeRules.decimalSeparator}
          steps={getWorkbookFontSizeSteps(fontSize)} highlighted={fontSize !== undefined}
          onCommit={(size) => setFontSize(size ?? undefined)} onStep={(delta) => setFontSize(stepWorkbookFontSize(fontSize, delta))} />
      </div>
      <div className="flex min-w-0 items-center gap-1">
        {styleButton(t("conditionalFormat.bold"), styleBold, setStyleBold, <BoldIcon />)}
        {styleButton(t("conditionalFormat.italic"), styleItalic, setStyleItalic, <ItalicIcon />)}
        {styleButton(t("conditionalFormat.underline"), styleUnderline, setStyleUnderline, <UnderlineIcon />)}
        {styleButton(t("conditionalFormat.strikethrough"), styleStrikethrough, setStyleStrikethrough, <StrikethroughIcon />)}
        <div className="mx-1 h-6 w-px bg-surface-active" aria-hidden="true" />
        <div onFocus={clearReferenceTarget}>
          <ColorPicker
            title={t("conditionalFormat.fillColor")}
            menuLabel={t("toolbar.backgroundColorOptions")}
            getSwatchAriaLabel={(color) => t("toolbar.useBackgroundColor", { color })}
            moreColorsInputLabel={t("toolbar.backgroundColorMoreColors")}
            moreColorsLabel={t("toolbar.moreColors")}
            customColorsLabel={t("toolbar.customColors")}
            resetLabel={t("toolbar.reset")}
            moreColorsInputTestId="conditional-format-fill-color-more-input"
            color={fillColor}
            defaultColor={DEFAULT_FILL_COLOR}
            customColors={customColors}
            icon={<FillColorIcon color={fillColor} />}
            placement="top"
            onChange={setFillColor}
            onRememberCustomColor={onRememberCustomColor}
          />
        </div>
        <div onFocus={clearReferenceTarget}>
          <ColorPicker
            title={t("conditionalFormat.textColor")}
            menuLabel={t("toolbar.textColorOptions")}
            getSwatchAriaLabel={(color) => t("toolbar.useTextColor", { color })}
            moreColorsInputLabel={t("toolbar.textColorMoreColors")}
            moreColorsLabel={t("toolbar.moreColors")}
            customColorsLabel={t("toolbar.customColors")}
            resetLabel={t("toolbar.reset")}
            moreColorsInputTestId="conditional-format-text-color-more-input"
            color={textColor}
            defaultColor={DEFAULT_TEXT_COLOR}
            customColors={customColors}
            icon={<TextColorIcon color={textColor} />}
            placement="top"
            onChange={setTextColor}
            onRememberCustomColor={onRememberCustomColor}
          />
        </div>
      </div>
      <div className="flex min-w-0 items-center gap-1">
        <AlignmentButtons axis="horizontal" value={horizontalAlign} onSelect={toggleHorizontalAlign} />
        <div className="mx-1 h-6 w-px bg-surface-active" aria-hidden="true" />
        <AlignmentButtons axis="vertical" value={verticalAlign} onSelect={toggleVerticalAlign} />
        <div className="mx-1 h-6 w-px bg-surface-active" aria-hidden="true" />
        <WrapPicker inherit value={wrapStyle} onChange={setWrapStyle} />
      </div>
    </div>
  );
}
