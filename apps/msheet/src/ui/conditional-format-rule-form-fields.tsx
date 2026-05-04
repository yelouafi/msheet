import type { Dispatch, FocusEvent, SetStateAction } from "react";
import {
  type CellFormat,
  type CellWrapStyle,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import { ConditionalFormatRuleConditionFields } from "./conditional-format-rule-condition-fields";
import { ConditionalFormatRuleOutputFields } from "./conditional-format-rule-output-fields";
import {
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import { useUiStrings } from "./ui-i18n";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatRuleFormFieldsProps {
  activeRuleFamilyId: RulePickerGroupId;
  colorScaleStops: "2" | "3";
  currencySymbol: string;
  customColors: string[];
  dataBarAxisColor: string;
  dataBarColor: string;
  dataBarNegativeColor: string;
  dataBarShowValue: boolean;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  dateValue: string;
  dateValueErrorVisible: boolean;
  decimalSeparator: string;
  displayFormat: string | undefined;
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  formulaValue: string;
  formulaValueErrorVisible: boolean;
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
  needsDateValue: boolean;
  needsFormulaValue: boolean;
  needsNumericValue: boolean;
  needsRankedValue: boolean;
  needsSecondThreshold: boolean;
  needsTextValue: boolean;
  operator: ConditionalFormatConditionOption;
  rangeInvalid: boolean;
  rangeText: string;
  rankedMode: "count" | "percent";
  rankedValue: string;
  regularStyleOutputInvalid: boolean;
  ruleFamilyOptions: Array<{ value: RulePickerGroupId; label: string }>;
  ruleOptionChoices: Array<{ value: ConditionalFormatConditionOption; label: string }>;
  stopIfTrue: boolean;
  styleBold: boolean;
  styleItalic: boolean;
  styleStrikethrough: boolean;
  styleUnderline: boolean;
  textColor: string | undefined;
  textValue: string;
  textValueErrorVisible: boolean;
  thousandsSeparator: string;
  threshold: string;
  threshold2: string;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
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
  selectRuleFamily: (groupId: RulePickerGroupId) => void;
  selectRuleOperator: (operator: ConditionalFormatConditionOption) => void;
  setColorScaleStops: Dispatch<SetStateAction<"2" | "3">>;
  setDataBarAxisColor: (value: string) => void;
  setDataBarColor: (value: string) => void;
  setDataBarNegativeColor: (value: string) => void;
  setDataBarShowValue: (value: boolean) => void;
  setDateValue: (value: string) => void;
  setDisplayFormat: (value: string | undefined) => void;
  setFillColor: (value: string | undefined) => void;
  setFontFamily: (value: string | undefined) => void;
  setFontSize: (value: number | undefined) => void;
  setFormulaValue: (value: string) => void;
  setMaxColor: (value: string) => void;
  setMaxStopValue: (value: string) => void;
  setMidColor: (value: string) => void;
  setMidStopValue: (value: string) => void;
  setMinColor: (value: string) => void;
  setMinStopValue: (value: string) => void;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
  setRangeText: (value: string) => void;
  setStopIfTrue: (value: boolean) => void;
  setStyleBold: Dispatch<SetStateAction<boolean>>;
  setStyleItalic: Dispatch<SetStateAction<boolean>>;
  setStyleStrikethrough: Dispatch<SetStateAction<boolean>>;
  setStyleUnderline: Dispatch<SetStateAction<boolean>>;
  setTextColor: (value: string | undefined) => void;
  setTextValue: (value: string) => void;
  setThreshold: (value: string) => void;
  setThreshold2: (value: string) => void;
  setWrapStyle: (value: CellWrapStyle | undefined) => void;
  toggleHorizontalAlign: (align: NonNullable<CellFormat["align"]>) => void;
  toggleVerticalAlign: (align: NonNullable<CellFormat["verticalAlign"]>) => void;
}

export function ConditionalFormatRuleFormFields({
  activeRuleFamilyId,
  colorScaleStops,
  currencySymbol,
  customColors,
  dataBarAxisColor,
  dataBarColor,
  dataBarNegativeColor,
  dataBarShowValue,
  dateOrderPreference,
  dateValue,
  dateValueErrorVisible,
  decimalSeparator,
  displayFormat,
  fillColor,
  fontFamily,
  fontSize,
  formulaValue,
  formulaValueErrorVisible,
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
  needsDateValue,
  needsFormulaValue,
  needsNumericValue,
  needsRankedValue,
  needsSecondThreshold,
  needsTextValue,
  operator,
  rangeInvalid,
  rangeText,
  rankedMode,
  rankedValue,
  regularStyleOutputInvalid,
  ruleFamilyOptions,
  ruleOptionChoices,
  stopIfTrue,
  styleBold,
  styleItalic,
  styleStrikethrough,
  styleUnderline,
  textColor,
  textValue,
  textValueErrorVisible,
  thousandsSeparator,
  threshold,
  threshold2,
  threshold2ErrorVisible,
  thresholdErrorVisible,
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
  selectRuleFamily,
  selectRuleOperator,
  setColorScaleStops,
  setDataBarAxisColor,
  setDataBarColor,
  setDataBarNegativeColor,
  setDataBarShowValue,
  setDateValue,
  setDisplayFormat,
  setFillColor,
  setFontFamily,
  setFontSize,
  setFormulaValue,
  setMaxColor,
  setMaxStopValue,
  setMidColor,
  setMidStopValue,
  setMinColor,
  setMinStopValue,
  setRankedMode,
  setRankedValue,
  setRangeText,
  setStopIfTrue,
  setStyleBold,
  setStyleItalic,
  setStyleStrikethrough,
  setStyleUnderline,
  setTextColor,
  setTextValue,
  setThreshold,
  setThreshold2,
  setWrapStyle,
  toggleHorizontalAlign,
  toggleVerticalAlign,
}: ConditionalFormatRuleFormFieldsProps) {
  const { t } = useUiStrings();

  return (
    <div className="space-y-3">
      <ConditionalFormatRuleConditionFields
        activeRuleFamilyId={activeRuleFamilyId}
        dateValue={dateValue}
        dateValueErrorVisible={dateValueErrorVisible}
        formulaValue={formulaValue}
        formulaValueErrorVisible={formulaValueErrorVisible}
        needsDateValue={needsDateValue}
        needsFormulaValue={needsFormulaValue}
        needsNumericValue={needsNumericValue}
        needsRankedValue={needsRankedValue}
        needsSecondThreshold={needsSecondThreshold}
        needsTextValue={needsTextValue}
        operator={operator}
        rangeInvalid={rangeInvalid}
        rangeText={rangeText}
        rankedMode={rankedMode}
        rankedValue={rankedValue}
        ruleFamilyOptions={ruleFamilyOptions}
        ruleOptionChoices={ruleOptionChoices}
        textValue={textValue}
        textValueErrorVisible={textValueErrorVisible}
        threshold={threshold}
        threshold2={threshold2}
        threshold2ErrorVisible={threshold2ErrorVisible}
        thresholdErrorVisible={thresholdErrorVisible}
        clearReferenceTarget={clearReferenceTarget}
        focusReferenceTarget={focusReferenceTarget}
        getReferenceInputClass={getReferenceInputClass}
        handleReferenceInputActivity={handleReferenceInputActivity}
        handleReferenceInputChange={handleReferenceInputChange}
        registerReferenceInput={registerReferenceInput}
        selectRuleFamily={selectRuleFamily}
        selectRuleOperator={selectRuleOperator}
        setDateValue={setDateValue}
        setFormulaValue={setFormulaValue}
        setRankedMode={setRankedMode}
        setRankedValue={setRankedValue}
        setRangeText={setRangeText}
        setTextValue={setTextValue}
        setThreshold={setThreshold}
        setThreshold2={setThreshold2}
      />
      <ConditionalFormatRuleOutputFields
        colorScaleStops={colorScaleStops}
        currencySymbol={currencySymbol}
        customColors={customColors}
        dataBarAxisColor={dataBarAxisColor}
        dataBarColor={dataBarColor}
        dataBarNegativeColor={dataBarNegativeColor}
        dataBarShowValue={dataBarShowValue}
        dateOrderPreference={dateOrderPreference}
        decimalSeparator={decimalSeparator}
        displayFormat={displayFormat}
        fillColor={fillColor}
        fontFamily={fontFamily}
        fontSize={fontSize}
        functionLanguage={functionLanguage}
        horizontalAlign={horizontalAlign}
        locale={locale}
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
        needsColorScale={needsColorScale}
        needsDataBar={needsDataBar}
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
        focusReferenceTarget={focusReferenceTarget}
        getReferenceInputClass={getReferenceInputClass}
        handleReferenceInputActivity={handleReferenceInputActivity}
        handleReferenceInputChange={handleReferenceInputChange}
        onRememberCustomColor={onRememberCustomColor}
        registerReferenceInput={registerReferenceInput}
        selectColorScaleStopType={selectColorScaleStopType}
        setColorScaleStops={setColorScaleStops}
        setDataBarAxisColor={setDataBarAxisColor}
        setDataBarColor={setDataBarColor}
        setDataBarNegativeColor={setDataBarNegativeColor}
        setDataBarShowValue={setDataBarShowValue}
        setDisplayFormat={setDisplayFormat}
        setFillColor={setFillColor}
        setFontFamily={setFontFamily}
        setFontSize={setFontSize}
        setMaxColor={setMaxColor}
        setMaxStopValue={setMaxStopValue}
        setMidColor={setMidColor}
        setMidStopValue={setMidStopValue}
        setMinColor={setMinColor}
        setMinStopValue={setMinStopValue}
        setStyleBold={setStyleBold}
        setStyleItalic={setStyleItalic}
        setStyleStrikethrough={setStyleStrikethrough}
        setStyleUnderline={setStyleUnderline}
        setTextColor={setTextColor}
        setWrapStyle={setWrapStyle}
        toggleHorizontalAlign={toggleHorizontalAlign}
        toggleVerticalAlign={toggleVerticalAlign}
      />
      <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
        <input
          type="checkbox"
          className="h-4 w-4 rounded border-gray-300 text-blue-600"
          checked={stopIfTrue}
          onFocus={clearReferenceTarget}
          onChange={(event) => setStopIfTrue(event.target.checked)}
          aria-label={t("conditionalFormat.stopIfTrue")}
        />
        <span>{t("conditionalFormat.stopIfTrue")}</span>
      </label>
    </div>
  );
}
