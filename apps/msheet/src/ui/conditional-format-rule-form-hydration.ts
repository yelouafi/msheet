import type { ConditionalFormatRule } from "./spreadsheet-ui-session";
import {
  DEFAULT_COLOR_SCALE_MAX_COLOR,
  DEFAULT_COLOR_SCALE_MID_COLOR,
  DEFAULT_COLOR_SCALE_MIN_COLOR,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  formatColorScaleStopValue,
  formatDateOperandForInput,
  formatNumberOperandForInput,
  formatRuleRanges,
  formatTextOperandForInput,
  getColorScaleStopType,
  localizeConditionalFormulaForUi,
  mapTextOperatorToConditionOption,
} from "./conditional-format-panel-model";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";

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
    colorScaleStops: "2",
    dataBarAxisColor: DEFAULT_DATA_BAR_AXIS_COLOR,
    dataBarColor: DEFAULT_DATA_BAR_COLOR,
    dataBarNegativeColor: DEFAULT_DATA_BAR_NEGATIVE_COLOR,
    dataBarShowValue: true,
    dateValue: fallbackDateValue,
    displayFormat: regularFormat?.displayFormat,
    fillColor: rule.format.bgColor,
    fontFamily: regularFormat?.fontFamily,
    fontSize: regularFormat?.fontSize,
    formulaValue: "=",
    horizontalAlign: regularFormat?.align,
    maxColor: DEFAULT_COLOR_SCALE_MAX_COLOR,
    maxStopType: "max",
    maxStopValue: "",
    midColor: DEFAULT_COLOR_SCALE_MID_COLOR,
    midStopType: "mid",
    midStopValue: "",
    minColor: DEFAULT_COLOR_SCALE_MIN_COLOR,
    minStopType: "min",
    minStopValue: "",
    operator: "greaterThan",
    rangeText: formatRuleRanges(rule, rangeSeparator),
    rankedMode: "count",
    rankedValue: "10",
    stopIfTrue: rule.stopIfTrue === true,
    styleBold: rule.format.bold === true,
    styleItalic: rule.format.italic === true,
    styleStrikethrough: rule.format.strikethrough === true,
    styleUnderline: rule.format.underline === true,
    textColor: rule.format.textColor,
    textValue: "",
    threshold: "0",
    threshold2: "0",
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
