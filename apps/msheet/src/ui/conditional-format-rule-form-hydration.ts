import type { ConditionalFormatRuleReadView } from "./spreadsheet-ui-session";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";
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
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";
import { createDefaultConditionalFormatRuleFormValues } from "./conditional-format-rule-form-state";

interface HydrateConditionalFormatRuleFormArgs {
  fallbackDateValue: string;
  rangeSeparator: string;
  rule: ConditionalFormatRuleReadView;
  sessionBridge: ConditionalFormatSessionBridge;
}

export function hydrateConditionalFormatRuleForm({
  fallbackDateValue,
  rangeSeparator,
  rule,
  sessionBridge,
}: HydrateConditionalFormatRuleFormArgs): ConditionalFormatRuleDraftValues {
  const regularFormat = rule.condition.type !== "colorScale"
    && rule.condition.type !== "dataBar"
    && rule.condition.type !== "iconSet"
    ? rule.format
    : undefined;
  const values: ConditionalFormatRuleDraftValues = {
    ...createDefaultConditionalFormatRuleFormValues({
      dateValue: fallbackDateValue,
      rangeText: sessionBridge.formatRanges(rule.ranges, rangeSeparator),
    }),
    fillColor: rule.format.bgColor,
    displayFormat: regularFormat?.displayFormat,
    fontFamily: regularFormat?.fontFamily,
    fontSize: regularFormat?.fontSize,
    horizontalAlign: regularFormat?.align,
    pivotScope: rule.scope ? { ...rule.scope } : null,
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
      values.threshold = formatNumberOperandForInput(rule.condition.value, sessionBridge);
      if (rule.condition.operator === "between" || rule.condition.operator === "notBetween") {
        values.threshold2 = formatNumberOperandForInput(rule.condition.value2, sessionBridge);
      }
      break;
    case "text":
      values.operator = mapTextOperatorToConditionOption(rule.condition.operator);
      values.textValue = formatTextOperandForInput(rule.condition.value, sessionBridge);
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
      values.minStopValue = formatColorScaleStopValue(rule.condition.min, sessionBridge);
      values.midStopType = getColorScaleStopType(rule.condition.mid, "mid");
      values.midStopValue = formatColorScaleStopValue(rule.condition.mid, sessionBridge);
      values.maxStopType = getColorScaleStopType(rule.condition.max, "max");
      values.maxStopValue = formatColorScaleStopValue(rule.condition.max, sessionBridge);
      break;
    case "dataBar":
      values.operator = "dataBar";
      values.dataBarColor = rule.condition.color;
      values.dataBarNegativeColor = rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR;
      values.dataBarAxisColor = rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR;
      values.dataBarShowValue = rule.condition.showValue !== false;
      values.minStopType = getColorScaleStopType(rule.condition.min, "min");
      values.minStopValue = formatColorScaleStopValue(rule.condition.min, sessionBridge);
      values.maxStopType = getColorScaleStopType(rule.condition.max, "max");
      values.maxStopValue = formatColorScaleStopValue(rule.condition.max, sessionBridge);
      break;
    case "iconSet":
      values.operator = "iconSet";
      values.iconSet = rule.condition.iconSet;
      values.iconSetReverse = rule.condition.reverse === true;
      values.iconSetShowValue = rule.condition.showValue !== false;
      values.minStopType = rule.condition.thresholds[0].type;
      values.minStopValue = formatColorScaleStopValue(rule.condition.thresholds[0], sessionBridge);
      values.maxStopType = rule.condition.thresholds[1].type;
      values.maxStopValue = formatColorScaleStopValue(rule.condition.thresholds[1], sessionBridge);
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
      values.formulaValue = localizeConditionalFormulaForUi(rule.condition.formula, sessionBridge);
      break;
    case "date":
      values.operator = rule.condition.operator;
      values.dateValue = "value" in rule.condition
        ? formatDateOperandForInput(rule.condition.value, sessionBridge)
        : fallbackDateValue;
      break;
  }

  return values;
}
