import type { Dispatch, SetStateAction } from "react";
import {
  formatDisplayFormatPreview,
  getPreviewCellForDisplayFormat,
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ConditionalFormatRegularStylePreview } from "./conditional-format-regular-style-preview";
import { ConditionalFormatRegularStyleToolbar } from "./conditional-format-regular-style-toolbar";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

interface ConditionalFormatRegularStyleFieldsProps {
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
  regularStyleOutputInvalid: boolean;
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

export function ConditionalFormatRegularStyleFields({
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
  regularStyleOutputInvalid,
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
}: ConditionalFormatRegularStyleFieldsProps) {
  const { t } = useConditionalFormatUiStrings();
  const previewDisplay = displayFormat
    ? formatDisplayFormatPreview(
        getPreviewCellForDisplayFormat(
          displayFormat,
          currencySymbol,
          locale,
          dateOrderPreference,
        ),
        displayFormat,
        locale,
        dateOrderPreference,
        decimalSeparator,
        thousandsSeparator,
        functionLanguage,
      )
    : { text: t("conditionalFormat.preview") };

  return (
    <>
      <ConditionalFormatRegularStyleToolbar
        currencySymbol={currencySymbol}
        customColors={customColors}
        dateOrderPreference={dateOrderPreference}
        decimalSeparator={decimalSeparator}
        displayFormat={displayFormat}
        fillColor={fillColor}
        fontFamily={fontFamily}
        fontSize={fontSize}
        functionLanguage={functionLanguage}
        horizontalAlign={horizontalAlign}
        locale={locale}
        styleBold={styleBold}
        styleItalic={styleItalic}
        styleStrikethrough={styleStrikethrough}
        styleUnderline={styleUnderline}
        textColor={textColor}
        thousandsSeparator={thousandsSeparator}
        verticalAlign={verticalAlign}
        wrapStyle={wrapStyle}
        clearReferenceTarget={clearReferenceTarget}
        onRememberCustomColor={onRememberCustomColor}
        setDisplayFormat={setDisplayFormat}
        setFillColor={setFillColor}
        setFontFamily={setFontFamily}
        setFontSize={setFontSize}
        setStyleBold={setStyleBold}
        setStyleItalic={setStyleItalic}
        setStyleStrikethrough={setStyleStrikethrough}
        setStyleUnderline={setStyleUnderline}
        setTextColor={setTextColor}
        setWrapStyle={setWrapStyle}
        toggleHorizontalAlign={toggleHorizontalAlign}
        toggleVerticalAlign={toggleVerticalAlign}
      />
      <ConditionalFormatRegularStylePreview
        fillColor={fillColor}
        fontFamily={fontFamily}
        fontSize={fontSize}
        horizontalAlign={horizontalAlign}
        previewColor={previewDisplay.color}
        previewText={previewDisplay.text}
        regularStyleOutputInvalid={regularStyleOutputInvalid}
        styleBold={styleBold}
        styleItalic={styleItalic}
        styleStrikethrough={styleStrikethrough}
        styleUnderline={styleUnderline}
        textColor={textColor}
        verticalAlign={verticalAlign}
        wrapStyle={wrapStyle}
      />
    </>
  );
}
