import type { SpreadsheetTableTotalFunction } from "./spreadsheet-ui-session";
import type { UiMessageKey } from "./ui-messages";

export const TABLE_TOTAL_FUNCTION_OPTIONS: SpreadsheetTableTotalFunction[] = [
  "none",
  "sum",
  "average",
  "count",
  "countNums",
  "min",
  "max",
  "stdDev",
  "var",
];

export const TABLE_TOTAL_FUNCTION_LABEL_KEYS: Record<SpreadsheetTableTotalFunction, UiMessageKey> = {
  none: "toolbar.tableTotalFunction.none",
  sum: "toolbar.tableTotalFunction.sum",
  average: "toolbar.tableTotalFunction.average",
  count: "toolbar.tableTotalFunction.count",
  countNums: "toolbar.tableTotalFunction.countNums",
  min: "toolbar.tableTotalFunction.min",
  max: "toolbar.tableTotalFunction.max",
  stdDev: "toolbar.tableTotalFunction.stdDev",
  var: "toolbar.tableTotalFunction.var",
};
