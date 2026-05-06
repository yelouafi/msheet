import type { ConditionalFormatRule } from "./spreadsheet-ui-session";
import {
  DEFAULT_COLOR_SCALE_MID_COLOR,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  formatColorScaleStopValue,
  getColorScaleStopType,
} from "./conditional-format-visual-model";
import {
  formatDateOperandForInput,
  formatNumberOperandForInput,
  formatTextOperandForInput,
  localizeConditionalFormulaForUi,
} from "./conditional-format-operand-input";
import {
  mapTextOperatorToConditionOption,
} from "./conditional-format-rule-options";
import { formatRuleRanges } from "./conditional-format-rule-ranges";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";
import { createDefaultConditionalFormatRuleFormValues } from "./conditional-format-rule-form-state";

interface HydrateConditionalFormatRuleFormArgs {
  fallbackDateValue: string;
  rangeSeparator: string;
  rule: ConditionalFormatRule;
}

export function hydrateConditionalFormatRuleForm({
  fallbackDateValue,
  rangeSeparator,
  rule,
}: HydrateConditionalFormatRuleFormArgs): ConditionalFormatRuleDraftValues {
  const regularFormat = rule.condition.type !== "colorScale"
    && rule.condition.type !== "dataBar"
    ? rule.format
    : undefined;
  const values: ConditionalFormatRuleDraftValues = {
    ...createDefaultConditionalFormatRuleFormValues({
      dateValue: fallbackDateValue,
      rangeText: formatRuleRanges(rule, rangeSeparator),
    }),
    fillColor: rule.format.bgColor,
    displayFormat: regularFormat?.displayFormat,
    fontFamily: regularFormat?.fontFamily,
    fontSize: regularFormat?.fontSize,
    horizontalAlign: regularFormat?.align,
    stopIfTrue: rule.stopIfTrue === true,
    styleBold: rule.format.bold === true,
    styleItalic: rule.format.italic === true,
    styleStrikethrough: rule.format.strikethrough === true,
    styleUnderline: rule.format.underline === true,
    textColor: rule.format.textColor,
    verticalAlign: regularFormat?.verticalAlign,
    wrapStyle: regularFormat?.wrapStyle,
  };

  switch (rule.condition.type) {
    case "cellValue":
      values.operator = rule.condition.operator;
      values.threshold = formatNumberOperandForInput(rule.condition.value);
      if (rule.condition.operator === "between" || rule.condition.operator === "notBetween") {
        values.threshold2 = formatNumberOperandForInput(rule.condition.value2);
      }
      break;
    case "text":
      values.operator = mapTextOperatorToConditionOption(rule.condition.operator);
      values.textValue = formatTextOperandForInput(rule.condition.value);
      break;
    case "blank":
      values.operator = rule.condition.operator;
      break;
    case "error":
      values.operator = rule.condition.operator;
      break;
    case "duplicateValues":
      values.operator = rule.condition.operator === "duplicate" ? "duplicateValues" : "uniqueValues";
      break;
    case "colorScale":
      values.operator = "colorScale";
      values.minColor = rule.condition.minColor;
      values.midColor = rule.condition.midColor ?? DEFAULT_COLOR_SCALE_MID_COLOR;
      values.maxColor = rule.condition.maxColor;
      values.colorScaleStops = rule.condition.midColor ? "3" : "2";
      values.minStopType = getColorScaleStopType(rule.condition.min, "min");
      values.minStopValue = formatColorScaleStopValue(rule.condition.min);
      values.midStopType = getColorScaleStopType(rule.condition.mid, "mid");
      values.midStopValue = formatColorScaleStopValue(rule.condition.mid);
      values.maxStopType = getColorScaleStopType(rule.condition.max, "max");
      values.maxStopValue = formatColorScaleStopValue(rule.condition.max);
      break;
    case "dataBar":
      values.operator = "dataBar";
      values.dataBarColor = rule.condition.color;
      values.dataBarNegativeColor = rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR;
      values.dataBarAxisColor = rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR;
      values.dataBarShowValue = rule.condition.showValue !== false;
      values.minStopType = getColorScaleStopType(rule.condition.min, "min");
      values.minStopValue = formatColorScaleStopValue(rule.condition.min);
      values.maxStopType = getColorScaleStopType(rule.condition.max, "max");
      values.maxStopValue = formatColorScaleStopValue(rule.condition.max);
      break;
    case "rankedValues":
      values.operator = rule.condition.direction === "top" ? "topRankedValues" : "bottomRankedValues";
      values.rankedValue = String(rule.condition.value);
      values.rankedMode = rule.condition.mode;
      break;
    case "averageValues":
      values.operator = rule.condition.operator;
      break;
    case "formula":
      values.operator = "customFormula";
      values.formulaValue = localizeConditionalFormulaForUi(rule.condition.formula);
      break;
    case "date":
      values.operator = rule.condition.operator;
      values.dateValue = "value" in rule.condition
        ? formatDateOperandForInput(rule.condition.value)
        : fallbackDateValue;
      break;
  }

  return values;
}
