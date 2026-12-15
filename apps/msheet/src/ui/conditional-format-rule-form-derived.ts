import type { ConcreteCellFormat as CellFormat, SelectionRange } from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
import {
  hasExplicitFalseTextStyle,
  hasPreservedRegularStyleOutput,
} from "./conditional-format-style-model";
import {
  isCellValueOperator,
  isDateOperator,
  isFormulaOperator,
  isRankedValueOperator,
  isRelativeDateOperator,
  isTextOperator,
  isTwoValueOperator,
} from "./conditional-format-rule-options";
import {
  isValidColorScaleStopInput,
  isValidIconSetThresholdInput,
} from "./conditional-format-visual-model";
import {
  isValidDateOperandInput,
  isValidNumberOperandInput,
  isValidRankedValueInput,
  isValidTextOperandInput,
  normalizeConditionalFormulaInputForUi,
  shouldShowOperandError,
} from "./conditional-format-operand-input";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";
import type {
  ConditionalFormatRuleFormDerived,
  ConditionalFormatRuleFormValidation,
} from "./conditional-format-rule-form-contract";

interface DeriveConditionalFormatRuleFormStateArgs {
  editingRegularFormat: Partial<CellFormat> | undefined;
  formulaInput: ConditionalFormatFormulaInputService;
  parsedRanges: SelectionRange[] | null;
  values: ConditionalFormatRuleDraftValues;
}

interface ConditionalFormatRuleFormStateDerivation {
  canApply: boolean;
  derived: ConditionalFormatRuleFormDerived;
  validation: ConditionalFormatRuleFormValidation;
}

export function deriveConditionalFormatRuleFormState({
  editingRegularFormat,
  formulaInput,
  parsedRanges,
  values,
}: DeriveConditionalFormatRuleFormStateArgs): ConditionalFormatRuleFormStateDerivation {
  const {
    colorScaleStops,
    dateValue,
    displayFormat,
    fillColor,
    fontFamily,
    fontSize,
    formulaValue,
    horizontalAlign,
    maxStopType,
    maxStopValue,
    midStopType,
    midStopValue,
    minStopType,
    minStopValue,
    operator,
    rankedMode,
    rankedValue,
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
  const needsNumericValue = isCellValueOperator(operator);
  const needsSecondThreshold = isCellValueOperator(operator) && isTwoValueOperator(operator);
  const needsTextValue = isTextOperator(operator);
  const needsFormulaValue = isFormulaOperator(operator);
  const needsDateValue = isDateOperator(operator) && !isRelativeDateOperator(operator);
  const needsColorScale = operator === "colorScale";
  const needsDataBar = operator === "dataBar";
  const needsIconSet = operator === "iconSet";
  const needsRankedValue = isRankedValueOperator(operator);
  const regularStyleOutputInvalid = !needsColorScale
    && !needsDataBar
    && !needsIconSet
    && !fillColor
    && !textColor
    && !styleBold
    && !styleItalic
    && !styleUnderline
    && !styleStrikethrough
    && !fontFamily
    && fontSize === undefined
    && !wrapStyle
    && !displayFormat
    && !horizontalAlign
    && !verticalAlign
    && !hasExplicitFalseTextStyle(editingRegularFormat)
    && !hasPreservedRegularStyleOutput(editingRegularFormat);
  const rangeInvalid = values.pivotScope === null && parsedRanges === null;
  const thresholdInvalid = needsNumericValue
    && !isValidNumberOperandInput(threshold, formulaInput);
  const threshold2Invalid = needsSecondThreshold
    && !isValidNumberOperandInput(threshold2, formulaInput);
  const textValueInvalid = needsTextValue
    && !isValidTextOperandInput(textValue, formulaInput);
  const formulaValueInvalid = needsFormulaValue
    && normalizeConditionalFormulaInputForUi(formulaValue, formulaInput) === null;
  const dateValueInvalid = needsDateValue
    && !isValidDateOperandInput(dateValue, formulaInput);
  const rankedValueInvalid = needsRankedValue && !isValidRankedValueInput(rankedValue, rankedMode);
  const minStopInvalid = needsIconSet
    ? !isValidIconSetThresholdInput(minStopType, minStopValue, formulaInput)
    : (needsColorScale || needsDataBar)
      && !isValidColorScaleStopInput(minStopType, minStopValue, formulaInput);
  const midStopInvalid = needsColorScale
    && colorScaleStops === "3"
    && !isValidColorScaleStopInput(midStopType, midStopValue, formulaInput);
  const maxStopInvalid = needsIconSet
    ? !isValidIconSetThresholdInput(maxStopType, maxStopValue, formulaInput)
    : (needsColorScale || needsDataBar)
      && !isValidColorScaleStopInput(maxStopType, maxStopValue, formulaInput);
  const thresholdErrorVisible = shouldShowOperandError(threshold, thresholdInvalid);
  const threshold2ErrorVisible = shouldShowOperandError(threshold2, threshold2Invalid);
  const textValueErrorVisible = shouldShowOperandError(textValue, textValueInvalid);
  const formulaValueErrorVisible = shouldShowOperandError(formulaValue, formulaValueInvalid);
  const dateValueErrorVisible = shouldShowOperandError(dateValue, dateValueInvalid);
  const canApply = !thresholdInvalid
    && !threshold2Invalid
    && !textValueInvalid
    && !formulaValueInvalid
    && !dateValueInvalid
    && !rankedValueInvalid
    && !minStopInvalid
    && !midStopInvalid
    && !maxStopInvalid
    && !regularStyleOutputInvalid
    && !rangeInvalid;

  return {
    canApply,
    derived: {
      needsColorScale,
      needsDataBar,
      needsIconSet,
      needsDateValue,
      needsFormulaValue,
      needsNumericValue,
      needsRankedValue,
      needsSecondThreshold,
      needsTextValue,
    },
    validation: {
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
    },
  };
}
