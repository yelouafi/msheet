import type { Dispatch, FocusEvent, SetStateAction } from "react";
import {
  type CellFormat,
  type CellWrapStyle,
  type ConditionalFormatPivotScope,
  type ConditionalFormatIconSetId,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import {
  type ConditionalFormatConditionOption,
  type RulePickerGroupId,
} from "./conditional-format-rule-options";
import type { ColorScaleStopType } from "./conditional-format-visual-model";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

export interface ConditionalFormatRuleFormValues {
  colorScaleStops: "2" | "3";
  customColors: readonly string[];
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
  iconSet: ConditionalFormatIconSetId;
  iconSetReverse: boolean;
  iconSetShowValue: boolean;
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
  pivotScope: ConditionalFormatPivotScope | null;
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
  needsIconSet: boolean;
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
  pickingReferenceTarget: ConditionalFormatReferenceTarget | null;
  toggleReferencePicking: (target: ReferenceInputTarget) => void;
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
  setIconSet: (value: ConditionalFormatIconSetId) => void;
  setIconSetReverse: (value: boolean) => void;
  setIconSetShowValue: (value: boolean) => void;
  setMaxColor: (value: string) => void;
  setMaxStopValue: (value: string) => void;
  setMidColor: (value: string) => void;
  setMidStopValue: (value: string) => void;
  setMinColor: (value: string) => void;
  setMinStopValue: (value: string) => void;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
  setRangeText: (value: string) => void;
  setPivotScope: (value: ConditionalFormatPivotScope | null) => void;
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
