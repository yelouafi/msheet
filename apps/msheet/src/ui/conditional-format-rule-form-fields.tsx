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

export interface ConditionalFormatRuleFormValues {
  colorScaleStops: "2" | "3";
  customColors: string[];
  dataBarAxisColor: string;
  dataBarColor: string;
  dataBarNegativeColor: string;
  dataBarShowValue: boolean;
  dateValue: string;
  displayFormat: string | undefined;
  fillColor: string | undefined;
  fontFamily: string | undefined;
  fontSize: number | undefined;
  formulaValue: string;
  horizontalAlign: CellFormat["align"] | undefined;
  maxColor: string;
  maxStopType: ColorScaleStopType;
  maxStopValue: string;
  midColor: string;
  midStopType: ColorScaleStopType;
  midStopValue: string;
  minColor: string;
  minStopType: ColorScaleStopType;
  minStopValue: string;
  operator: ConditionalFormatConditionOption;
  rangeText: string;
  rankedMode: "count" | "percent";
  rankedValue: string;
  stopIfTrue: boolean;
  styleBold: boolean;
  styleItalic: boolean;
  styleStrikethrough: boolean;
  styleUnderline: boolean;
  textColor: string | undefined;
  textValue: string;
  threshold: string;
  threshold2: string;
  verticalAlign: CellFormat["verticalAlign"] | undefined;
  wrapStyle: CellWrapStyle | undefined;
}

export interface ConditionalFormatRuleFormValidation {
  dateValueErrorVisible: boolean;
  formulaValueErrorVisible: boolean;
  maxStopInvalid: boolean;
  midStopInvalid: boolean;
  minStopInvalid: boolean;
  rangeInvalid: boolean;
  regularStyleOutputInvalid: boolean;
  textValueErrorVisible: boolean;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
}

export interface ConditionalFormatRuleFormDerived {
  needsColorScale: boolean;
  needsDataBar: boolean;
  needsDateValue: boolean;
  needsFormulaValue: boolean;
  needsNumericValue: boolean;
  needsRankedValue: boolean;
  needsSecondThreshold: boolean;
  needsTextValue: boolean;
}

export interface ConditionalFormatRuleFormRuleOptions {
  activeRuleFamilyId: RulePickerGroupId;
  ruleFamilyOptions: Array<{ value: RulePickerGroupId; label: string }>;
  ruleOptionChoices: Array<{ value: ConditionalFormatConditionOption; label: string }>;
}

export interface ConditionalFormatRuleFormFormatSettings {
  currencySymbol: string;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"] | undefined;
  locale: string | undefined;
  thousandsSeparator: string;
}

export interface ConditionalFormatRuleFormReferenceEditing {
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
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
}

export interface ConditionalFormatRuleFormActions {
  onRememberCustomColor: (color: string) => void;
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

interface ConditionalFormatRuleFormFieldsProps {
  actions: ConditionalFormatRuleFormActions;
  derived: ConditionalFormatRuleFormDerived;
  formatSettings: ConditionalFormatRuleFormFormatSettings;
  referenceEditing: ConditionalFormatRuleFormReferenceEditing;
  ruleOptions: ConditionalFormatRuleFormRuleOptions;
  validation: ConditionalFormatRuleFormValidation;
  values: ConditionalFormatRuleFormValues;
}

export function ConditionalFormatRuleFormFields({
  actions,
  derived,
  formatSettings,
  referenceEditing,
  ruleOptions,
  validation,
  values,
}: ConditionalFormatRuleFormFieldsProps) {
  const {
    colorScaleStops,
    customColors,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    dateValue,
    displayFormat,
    fillColor,
    fontFamily,
    fontSize,
    formulaValue,
    horizontalAlign,
    maxColor,
    maxStopType,
    maxStopValue,
    midColor,
    midStopType,
    midStopValue,
    minColor,
    minStopType,
    minStopValue,
    operator,
    rangeText,
    rankedMode,
    rankedValue,
    stopIfTrue,
    styleBold,
    styleItalic,
    styleStrikethrough,
    styleUnderline,
    textColor,
    textValue,
    threshold,
    threshold2,
    verticalAlign,
    wrapStyle,
  } = values;
  const {
    dateValueErrorVisible,
    formulaValueErrorVisible,
    maxStopInvalid,
    midStopInvalid,
    minStopInvalid,
    rangeInvalid,
    regularStyleOutputInvalid,
    textValueErrorVisible,
    threshold2ErrorVisible,
    thresholdErrorVisible,
  } = validation;
  const {
    needsColorScale,
    needsDataBar,
    needsDateValue,
    needsFormulaValue,
    needsNumericValue,
    needsRankedValue,
    needsSecondThreshold,
    needsTextValue,
  } = derived;
  const {
    activeRuleFamilyId,
    ruleFamilyOptions,
    ruleOptionChoices,
  } = ruleOptions;
  const {
    currencySymbol,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  } = formatSettings;
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    getReferenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
  } = referenceEditing;
  const {
    onRememberCustomColor,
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
  } = actions;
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
