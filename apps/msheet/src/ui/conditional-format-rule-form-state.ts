import {
  DEFAULT_COLOR_SCALE_MAX_COLOR,
  DEFAULT_COLOR_SCALE_MID_COLOR,
  DEFAULT_COLOR_SCALE_MIN_COLOR,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
} from "./conditional-format-visual-model";
import {
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
} from "./conditional-format-style-model";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";

interface CreateDefaultConditionalFormatRuleFormValuesArgs {
  dateValue: string;
  rangeText: string;
}

export function createDefaultConditionalFormatRuleFormValues({
  dateValue,
  rangeText,
}: CreateDefaultConditionalFormatRuleFormValuesArgs): ConditionalFormatRuleDraftValues {
  return {
    colorScaleStops: "2",
    dataBarAxisColor: DEFAULT_DATA_BAR_AXIS_COLOR,
    dataBarColor: DEFAULT_DATA_BAR_COLOR,
    dataBarNegativeColor: DEFAULT_DATA_BAR_NEGATIVE_COLOR,
    dataBarShowValue: true,
    dateValue,
    displayFormat: undefined,
    fillColor: DEFAULT_FILL_COLOR,
    fontFamily: undefined,
    fontSize: undefined,
    formulaValue: "=",
    horizontalAlign: undefined,
    iconSet: "3Arrows",
    iconSetReverse: false,
    iconSetShowValue: true,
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
    pivotScope: null,
    rangeText,
    rankedMode: "count",
    rankedValue: "10",
    stopIfTrue: false,
    styleBold: false,
    styleItalic: false,
    styleStrikethrough: false,
    styleUnderline: false,
    textColor: DEFAULT_TEXT_COLOR,
    textValue: "",
    threshold: "0",
    threshold2: "0",
    verticalAlign: undefined,
    wrapStyle: undefined,
  };
}
