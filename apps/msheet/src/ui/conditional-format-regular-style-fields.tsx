import type { Dispatch, SetStateAction } from "react";
import {
  formatDisplayFormatPreview,
  getPreviewCellForDisplayFormat,
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ColorPickerButton } from "./ColorPickerButton";
import { ConditionalDisplayFormatPicker } from "./conditional-format-display-format-picker";
import {
  ConditionalFontFamilyPicker,
  ConditionalFontSizeControls,
} from "./conditional-format-font-controls";
import { FormatToolbarButton } from "./conditional-format-toolbar-button";
import { ConditionalWrapPicker } from "./conditional-format-wrap-picker";
import {
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
} from "./conditional-format-panel-model";
import {
  AlignIcon,
  BoldIcon,
  FillColorIcon,
  ItalicIcon,
  StrikethroughIcon,
  TextColorIcon,
  UnderlineIcon,
  VerticalAlignIcon,
} from "./icons";
import { useUiStrings } from "./ui-i18n";

interface ConditionalFormatRegularStyleFieldsProps {
  currencySymbol: string;
  customColors: string[];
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
  const { t } = useUiStrings();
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
      <div
        className="space-y-2"
        role="toolbar"
        aria-label={t("conditionalFormat.formatToolbar")}
        onFocus={clearReferenceTarget}
      >
        <div className="flex min-w-0 items-center gap-1">
          <ConditionalDisplayFormatPicker
            value={displayFormat}
            currencySymbol={currencySymbol}
            locale={locale}
            functionLanguage={functionLanguage}
            dateOrderPreference={dateOrderPreference}
            decimalSeparator={decimalSeparator}
            thousandsSeparator={thousandsSeparator}
            onChange={setDisplayFormat}
          />
          <ConditionalFontFamilyPicker
            value={fontFamily}
            onChange={setFontFamily}
          />
          <ConditionalFontSizeControls
            value={fontSize}
            onChange={setFontSize}
          />
        </div>
        <div className="flex min-w-0 items-center gap-1">
          <FormatToolbarButton
            title={t("conditionalFormat.bold")}
            active={styleBold}
            onClick={() => setStyleBold((value) => !value)}
          >
            <BoldIcon />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("conditionalFormat.italic")}
            active={styleItalic}
            onClick={() => setStyleItalic((value) => !value)}
          >
            <ItalicIcon />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("conditionalFormat.underline")}
            active={styleUnderline}
            onClick={() => setStyleUnderline((value) => !value)}
          >
            <UnderlineIcon />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("conditionalFormat.strikethrough")}
            active={styleStrikethrough}
            onClick={() => setStyleStrikethrough((value) => !value)}
          >
            <StrikethroughIcon />
          </FormatToolbarButton>
          <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
          <div onFocus={clearReferenceTarget}>
            <ColorPickerButton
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
            <ColorPickerButton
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
          <FormatToolbarButton
            title={t("toolbar.alignLeft")}
            active={horizontalAlign === "left"}
            onClick={() => toggleHorizontalAlign("left")}
          >
            <AlignIcon type="left" />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("toolbar.alignCenter")}
            active={horizontalAlign === "center"}
            onClick={() => toggleHorizontalAlign("center")}
          >
            <AlignIcon type="center" />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("toolbar.alignRight")}
            active={horizontalAlign === "right"}
            onClick={() => toggleHorizontalAlign("right")}
          >
            <AlignIcon type="right" />
          </FormatToolbarButton>
          <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
          <FormatToolbarButton
            title={t("toolbar.alignTop")}
            active={verticalAlign === "top"}
            onClick={() => toggleVerticalAlign("top")}
          >
            <VerticalAlignIcon type="top" />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("toolbar.alignMiddle")}
            active={verticalAlign === "middle"}
            onClick={() => toggleVerticalAlign("middle")}
          >
            <VerticalAlignIcon type="middle" />
          </FormatToolbarButton>
          <FormatToolbarButton
            title={t("toolbar.alignBottom")}
            active={verticalAlign === "bottom"}
            onClick={() => toggleVerticalAlign("bottom")}
          >
            <VerticalAlignIcon type="bottom" />
          </FormatToolbarButton>
          <div className="mx-1 h-6 w-px bg-gray-200" aria-hidden="true" />
          <ConditionalWrapPicker
            value={wrapStyle}
            onChange={setWrapStyle}
          />
        </div>
      </div>
      <div
        className="flex min-h-[42px] rounded-md border border-gray-200 px-3 py-2 text-[13px] font-medium"
        style={{
          alignItems: verticalAlign === "top"
            ? "flex-start"
            : verticalAlign === "bottom"
              ? "flex-end"
              : "center",
          backgroundColor: fillColor ?? "#ffffff",
          color: textColor ?? previewDisplay.color ?? "#111827",
          fontFamily: fontFamily ?? undefined,
          fontSize: fontSize ? `${fontSize}px` : undefined,
          fontWeight: styleBold ? 700 : 500,
          fontStyle: styleItalic ? "italic" : undefined,
          justifyContent: horizontalAlign === "center"
            ? "center"
            : horizontalAlign === "right"
              ? "flex-end"
              : "flex-start",
          textAlign: horizontalAlign ?? "left",
          textDecorationLine: [
            styleUnderline ? "underline" : "",
            styleStrikethrough ? "line-through" : "",
          ].filter(Boolean).join(" ") || undefined,
          overflow: wrapStyle === "clip" ? "hidden" : undefined,
          textOverflow: wrapStyle === "clip" ? "clip" : undefined,
          whiteSpace: wrapStyle === "wrap" ? "normal" : "nowrap",
        }}
      >
        {previewDisplay.text}
      </div>
      {regularStyleOutputInvalid ? (
        <span id="conditional-format-style-error" className="mt-1 block text-[12px] text-red-600">
          {t("conditionalFormat.styleRequired")}
        </span>
      ) : null}
    </>
  );
}
