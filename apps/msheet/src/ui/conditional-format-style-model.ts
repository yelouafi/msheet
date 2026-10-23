import type { ConcreteCellFormat as CellFormat } from "./spreadsheet-ui-session";

export {DEFAULT_HIGHLIGHT_FILL_COLOR as DEFAULT_FILL_COLOR, DEFAULT_HIGHLIGHT_TEXT_COLOR as DEFAULT_TEXT_COLOR} from "./spreadsheet-ui-session";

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
