import type {
  CellFormat,
  ConditionalFormatAverageValueOperator,
  ConditionalFormatBlankOperator,
  ConditionalFormatCellValueOperator,
  ConditionalFormatDateOperator,
  ConditionalFormatDuplicateValueOperator,
  ConditionalFormatErrorOperator,
  ConditionalFormatIconSetId,
  ConditionalFormatRankedValueDirection,
  ConditionalFormatRankedValueMode,
  ConditionalFormatTextOperator,
} from "@msheet/core/types";

export const DEFAULT_DATA_BAR_NEGATIVE_COLOR = "#ea4335";
export const DEFAULT_DATA_BAR_AXIS_COLOR = "#6b7280";

export const CONDITIONAL_FORMAT_ICON_SET_IDS = new Set<ConditionalFormatIconSetId>([
  "3Arrows",
  "3ArrowsGray",
  "3TrafficLights1",
  "3TrafficLights2",
]);

export const CONDITIONAL_FORMAT_KEYS: Array<keyof CellFormat> = [
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "fontFamily",
  "fontSize",
  "textColor",
  "bgColor",
  "align",
  "verticalAlign",
  "wrapStyle",
  "displayFormat",
  "displayFormatSource",
  "dataBar",
  "iconSet",
];

export const CELL_VALUE_OPERATORS = new Set<ConditionalFormatCellValueOperator>([
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "equalTo",
  "notEqualTo",
  "between",
  "notBetween",
]);

export const TEXT_OPERATORS = new Set<ConditionalFormatTextOperator>([
  "contains",
  "notContains",
  "beginsWith",
  "endsWith",
  "equalTo",
]);

export const BLANK_OPERATORS = new Set<ConditionalFormatBlankOperator>([
  "blank",
  "nonBlank",
]);

export const ERROR_OPERATORS = new Set<ConditionalFormatErrorOperator>([
  "error",
  "nonError",
]);

export const DUPLICATE_VALUE_OPERATORS = new Set<ConditionalFormatDuplicateValueOperator>([
  "duplicate",
  "unique",
]);

export const RANKED_VALUE_DIRECTIONS = new Set<ConditionalFormatRankedValueDirection>([
  "top",
  "bottom",
]);

export const RANKED_VALUE_MODES = new Set<ConditionalFormatRankedValueMode>([
  "count",
  "percent",
]);

export const AVERAGE_VALUE_OPERATORS = new Set<ConditionalFormatAverageValueOperator>([
  "aboveAverage",
  "belowAverage",
  "atOrAboveAverage",
  "atOrBelowAverage",
]);

export const DATE_OPERATORS = new Set<ConditionalFormatDateOperator>([
  "dateIs",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
  "today",
  "yesterday",
  "tomorrow",
  "last7Days",
  "lastWeek",
  "thisWeek",
  "nextWeek",
  "lastMonth",
  "thisMonth",
  "nextMonth",
]);

export const NUMBER_COMPARISON_EPSILON = 1e-9;
