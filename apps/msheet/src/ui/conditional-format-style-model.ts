import type { ConcreteCellFormat as CellFormat } from "./spreadsheet-ui-session";

export const DEFAULT_FILL_COLOR = "#fce8e6";
export const DEFAULT_TEXT_COLOR = "#a50e0e";

const REGULAR_RULE_UI_STYLE_KEYS = new Set<string>([
  "bgColor",
  "textColor",
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "fontFamily",
  "fontSize",
  "align",
  "verticalAlign",
  "wrapStyle",
  "displayFormat",
  "displayFormatSource",
]);

export function hasPreservedRegularStyleOutput(format: Partial<CellFormat> | undefined): boolean {
  return Object.entries(format ?? {}).some(([key, value]) => (
    value !== undefined && !REGULAR_RULE_UI_STYLE_KEYS.has(key)
  ));
}

export function hasExplicitFalseTextStyle(format: Partial<CellFormat> | undefined): boolean {
  return format?.bold === false
    || format?.italic === false
    || format?.underline === false
    || format?.strikethrough === false;
}
