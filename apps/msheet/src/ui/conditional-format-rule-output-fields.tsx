import type { Dispatch, FocusEvent, SetStateAction } from "react";
import {
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ConditionalFormatColorScaleFields } from "./conditional-format-color-scale-fields";
import { ConditionalFormatDataBarFields } from "./conditional-format-data-bar-fields";
import { ConditionalFormatRegularStyleFields } from "./conditional-format-regular-style-fields";
import {
  type ColorScaleStopType,
  type ConditionalFormatReferenceTarget,
} from "./conditional-format-panel-model";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatRuleOutputFieldsProps {
  colorScaleStops: "2" | "3";
  currencySymbol: string;
  customColors: string[];
  dataBarAxisColor: string;
  dataBarColor: string;
  dataBarNegativeColor: string;
  dataBarShowValue: boolean;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  displayFormat: string | undefined;
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  horizontalAlign: CellFormat["align"] | undefined;
  locale: string | undefined;
  maxColor: string;
  maxStopInvalid: boolean;
  maxStopType: ColorScaleStopType;
  maxStopValue: string;
  midColor: string;
  midStopInvalid: boolean;
  midStopType: ColorScaleStopType;
  midStopValue: string;
  minColor: string;
  minStopInvalid: boolean;
  minStopType: ColorScaleStopType;
  minStopValue: string;
  needsColorScale: boolean;
  needsDataBar: boolean;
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
  focusReferenceTarget: (
    target: ReferenceInputTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => void;
  getReferenceInputClass: (
    target: ReferenceInputTarget,
    baseClassName: string,
    options?: { invalid?: boolean },
  ) => string;
  handleReferenceInputActivity: (
    target: ReferenceInputTarget,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  handleReferenceInputChange: (
    target: ReferenceInputTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  onRememberCustomColor: (color: string) => void;
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
  selectColorScaleStopType: (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => void;
  setColorScaleStops: Dispatch<SetStateAction<"2" | "3">>;
  setDataBarAxisColor: (value: string) => void;
  setDataBarColor: (value: string) => void;
  setDataBarNegativeColor: (value: string) => void;
  setDataBarShowValue: (value: boolean) => void;
  setDisplayFormat: (value: string | undefined) => void;
  setFillColor: (value: string | undefined) => void;
  setFontFamily: (value: string | undefined) => void;
  setFontSize: (value: number | undefined) => void;
  setMaxColor: (value: string) => void;
  setMaxStopValue: (value: string) => void;
  setMidColor: (value: string) => void;
  setMidStopValue: (value: string) => void;
  setMinColor: (value: string) => void;
  setMinStopValue: (value: string) => void;
  setStyleBold: Dispatch<SetStateAction<boolean>>;
  setStyleItalic: Dispatch<SetStateAction<boolean>>;
  setStyleStrikethrough: Dispatch<SetStateAction<boolean>>;
  setStyleUnderline: Dispatch<SetStateAction<boolean>>;
  setTextColor: (value: string | undefined) => void;
  setWrapStyle: (value: CellWrapStyle | undefined) => void;
  toggleHorizontalAlign: (align: NonNullable<CellFormat["align"]>) => void;
  toggleVerticalAlign: (align: NonNullable<CellFormat["verticalAlign"]>) => void;
}

export function ConditionalFormatRuleOutputFields({
  colorScaleStops,
  currencySymbol,
  customColors,
  dataBarAxisColor,
  dataBarColor,
  dataBarNegativeColor,
  dataBarShowValue,
  dateOrderPreference,
  decimalSeparator,
  displayFormat,
  fillColor,
  fontFamily,
  fontSize,
  functionLanguage,
  horizontalAlign,
  locale,
  maxColor,
  maxStopInvalid,
  maxStopType,
  maxStopValue,
  midColor,
  midStopInvalid,
  midStopType,
  midStopValue,
  minColor,
  minStopInvalid,
  minStopType,
  minStopValue,
  needsColorScale,
  needsDataBar,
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
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  onRememberCustomColor,
  registerReferenceInput,
  selectColorScaleStopType,
  setColorScaleStops,
  setDataBarAxisColor,
  setDataBarColor,
  setDataBarNegativeColor,
  setDataBarShowValue,
  setDisplayFormat,
  setFillColor,
  setFontFamily,
  setFontSize,
  setMaxColor,
  setMaxStopValue,
  setMidColor,
  setMidStopValue,
  setMinColor,
  setMinStopValue,
  setStyleBold,
  setStyleItalic,
  setStyleStrikethrough,
  setStyleUnderline,
  setTextColor,
  setWrapStyle,
  toggleHorizontalAlign,
  toggleVerticalAlign,
}: ConditionalFormatRuleOutputFieldsProps) {
  return (
    <div className="space-y-3 rounded-md border border-blue-100 bg-blue-50/45 px-3 py-3 shadow-[inset_3px_0_0_rgba(59,130,246,0.28)]">
      {needsColorScale ? (
        <ConditionalFormatColorScaleFields
          colorScaleStops={colorScaleStops}
          maxColor={maxColor}
          maxStopInvalid={maxStopInvalid}
          maxStopType={maxStopType}
          maxStopValue={maxStopValue}
          midColor={midColor}
          midStopInvalid={midStopInvalid}
          midStopType={midStopType}
          midStopValue={midStopValue}
          minColor={minColor}
          minStopInvalid={minStopInvalid}
          minStopType={minStopType}
          minStopValue={minStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
          setColorScaleStops={setColorScaleStops}
          setMaxColor={setMaxColor}
          setMaxStopValue={setMaxStopValue}
          setMidColor={setMidColor}
          setMidStopValue={setMidStopValue}
          setMinColor={setMinColor}
          setMinStopValue={setMinStopValue}
        />
      ) : needsDataBar ? (
        <ConditionalFormatDataBarFields
          dataBarAxisColor={dataBarAxisColor}
          dataBarColor={dataBarColor}
          dataBarNegativeColor={dataBarNegativeColor}
          dataBarShowValue={dataBarShowValue}
          maxStopInvalid={maxStopInvalid}
          maxStopType={maxStopType}
          maxStopValue={maxStopValue}
          minStopInvalid={minStopInvalid}
          minStopType={minStopType}
          minStopValue={minStopValue}
          clearReferenceTarget={clearReferenceTarget}
          focusReferenceTarget={focusReferenceTarget}
          getReferenceInputClass={getReferenceInputClass}
          handleReferenceInputActivity={handleReferenceInputActivity}
          handleReferenceInputChange={handleReferenceInputChange}
          registerReferenceInput={registerReferenceInput}
          selectColorScaleStopType={selectColorScaleStopType}
          setDataBarAxisColor={setDataBarAxisColor}
          setDataBarColor={setDataBarColor}
          setDataBarNegativeColor={setDataBarNegativeColor}
          setDataBarShowValue={setDataBarShowValue}
          setMaxStopValue={setMaxStopValue}
          setMinStopValue={setMinStopValue}
        />
      ) : (
        <ConditionalFormatRegularStyleFields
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
          regularStyleOutputInvalid={regularStyleOutputInvalid}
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
      )}
    </div>
  );
}
