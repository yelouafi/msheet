import type { ConcreteCellFormat as CellFormat } from "./spreadsheet-ui-session";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft-types";

export function buildConditionalFormatRegularRuleFormat(
  values: ConditionalFormatRuleDraftValues,
  editingRegularFormat: Partial<CellFormat> | undefined,
): Partial<CellFormat> {
  const {
    displayFormat,
    fillColor,
    fontFamily,
    fontSize,
    horizontalAlign,
    styleBold,
    styleItalic,
    styleStrikethrough,
    styleUnderline,
    textColor,
    verticalAlign,
    wrapStyle,
  } = values;
  const existingFormat = editingRegularFormat;
  const format: Partial<CellFormat> = {
    ...(existingFormat ?? {}),
  };

  if (fillColor) {
    format.bgColor = fillColor;
  } else {
    delete format.bgColor;
  }

  if (textColor) {
    format.textColor = textColor;
  } else {
    delete format.textColor;
  }

  if (styleBold) format.bold = true;
  else if (existingFormat?.bold === false) format.bold = false;
  else delete format.bold;

  if (styleItalic) format.italic = true;
  else if (existingFormat?.italic === false) format.italic = false;
  else delete format.italic;

  if (styleUnderline) format.underline = true;
  else if (existingFormat?.underline === false) format.underline = false;
  else delete format.underline;

  if (styleStrikethrough) format.strikethrough = true;
  else if (existingFormat?.strikethrough === false) format.strikethrough = false;
  else delete format.strikethrough;

  if (fontFamily) {
    format.fontFamily = fontFamily;
  } else {
    delete format.fontFamily;
  }

  if (fontSize !== undefined) {
    format.fontSize = fontSize;
  } else {
    delete format.fontSize;
  }

  if (wrapStyle) {
    format.wrapStyle = wrapStyle;
  } else {
    delete format.wrapStyle;
  }

  if (displayFormat) {
    format.displayFormat = displayFormat;
    delete format.displayFormatSource;
  } else {
    delete format.displayFormat;
    delete format.displayFormatSource;
  }

  if (horizontalAlign) {
    format.align = horizontalAlign;
  } else {
    delete format.align;
  }

  if (verticalAlign) {
    format.verticalAlign = verticalAlign;
  } else {
    delete format.verticalAlign;
  }

  return format;
}
