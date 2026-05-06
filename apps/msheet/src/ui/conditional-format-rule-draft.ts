import type {
  CellFormat,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatTextOperand,
  SelectionRange,
} from "./spreadsheet-ui-session";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import {
  isCellValueOperator,
  isDateOperator,
  isRelativeDateOperator,
  isTwoValueOperator,
  mapTextConditionOption,
} from "./conditional-format-rule-options";
import {
  isFormulaOperandInput,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
} from "./conditional-format-operand-input";
import type { ConditionalFormatRuleFormValues } from "./conditional-format-rule-form-contract";

export type ConditionalFormatRuleDraftValues = Omit<
  ConditionalFormatRuleFormValues,
  "customColors"
>;

export interface ConditionalFormatRuleDraft {
  condition: ConditionalFormatCondition;
  format: Partial<CellFormat>;
  ranges: SelectionRange[];
  stopIfTrue: boolean;
}

interface BuildConditionalFormatRuleDraftArgs {
  canApply: boolean;
  editingRegularFormat: Partial<CellFormat> | undefined;
  parsedRanges: SelectionRange[] | null;
  values: ConditionalFormatRuleDraftValues;
}

function buildFormulaOperand(value: string): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormulaInputForUi(value);
  return formula ? { kind: "formula", formula } : null;
}

function buildNumberOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  const numericValue = Number(trimmed);
  return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
}

function buildTextOperand(value: string): ConditionalFormatTextOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return trimmed.length > 0 ? trimmed : null;
}

function buildDateOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return parseDateInputValue(trimmed);
}

function buildColorScaleStop(
  stopType: ColorScaleStopType,
  value: string,
): ConditionalFormatColorScaleStop | null {
  switch (stopType) {
    case "min":
    case "mid":
    case "max":
      return { type: stopType };
    case "number": {
      const numericValue = Number(value.trim());
      return Number.isFinite(numericValue) ? { type: "number", value: numericValue } : null;
    }
    case "percent":
    case "percentile":
    {
      const numericValue = Number(value.trim());
      return Number.isFinite(numericValue) && numericValue >= 0 && numericValue <= 100
        ? { type: stopType, value: numericValue }
        : null;
    }
    case "formula": {
      const formula = buildFormulaOperand(value);
      return formula ? { type: "formula", value: formula } : null;
    }
  }
}

function buildDataBarStop(
  stopType: ColorScaleStopType,
  value: string,
): ConditionalFormatDataBarStop | null {
  if (stopType === "mid") return null;
  const stop = buildColorScaleStop(stopType, value);
  return stop && stop.type !== "mid" ? stop : null;
}

function buildCondition(values: ConditionalFormatRuleDraftValues): ConditionalFormatCondition | null {
  const {
    colorScaleStops,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    dateValue,
    formulaValue,
    maxColor,
    maxStopType,
    maxStopValue,
    midColor,
    midStopType,
    midStopValue,
    minColor,
    minStopType,
    minStopValue,
    operator,
    rankedMode,
    rankedValue,
    textValue,
    threshold,
    threshold2,
  } = values;

  if (isCellValueOperator(operator)) {
    const value = buildNumberOperand(threshold);
    if (value === null) return null;
    if (isTwoValueOperator(operator)) {
      const value2 = buildNumberOperand(threshold2);
      if (value2 === null) return null;
      return {
        type: "cellValue",
        operator,
        value,
        value2,
      };
    }

    return {
      type: "cellValue",
      operator,
      value,
    };
  }

  const textOperator = mapTextConditionOption(operator);
  if (textOperator) {
    const value = buildTextOperand(textValue);
    if (value === null) return null;
    return {
      type: "text",
      operator: textOperator,
      value,
    };
  }

  switch (operator) {
    case "blank":
      return {
        type: "blank",
        operator: "blank",
      };
    case "nonBlank":
      return {
        type: "blank",
        operator: "nonBlank",
      };
    case "error":
      return {
        type: "error",
        operator: "error",
      };
    case "nonError":
      return {
        type: "error",
        operator: "nonError",
      };
    case "duplicateValues":
      return {
        type: "duplicateValues",
        operator: "duplicate",
      };
    case "uniqueValues":
      return {
        type: "duplicateValues",
        operator: "unique",
      };
    case "colorScale":
    {
      const min = buildColorScaleStop(minStopType, minStopValue);
      const mid = colorScaleStops === "3" ? buildColorScaleStop(midStopType, midStopValue) : null;
      const max = buildColorScaleStop(maxStopType, maxStopValue);
      if (!min || !max || (colorScaleStops === "3" && !mid)) return null;
      return {
        type: "colorScale",
        minColor,
        ...(min.type === "min" ? {} : { min }),
        ...(colorScaleStops === "3" ? { midColor } : {}),
        ...(colorScaleStops === "3" && mid && mid.type !== "mid" ? { mid } : {}),
        maxColor,
        ...(max.type === "max" ? {} : { max }),
      };
    }
    case "dataBar":
    {
      const min = buildDataBarStop(minStopType, minStopValue);
      const max = buildDataBarStop(maxStopType, maxStopValue);
      if (!min || !max) return null;
      return {
        type: "dataBar",
        color: dataBarColor,
        ...(dataBarNegativeColor === DEFAULT_DATA_BAR_NEGATIVE_COLOR
          ? {}
          : { negativeColor: dataBarNegativeColor }),
        ...(dataBarAxisColor === DEFAULT_DATA_BAR_AXIS_COLOR
          ? {}
          : { axisColor: dataBarAxisColor }),
        ...(min.type === "min" ? {} : { min }),
        ...(max.type === "max" ? {} : { max }),
        ...(dataBarShowValue ? {} : { showValue: false }),
      };
    }
    case "topRankedValues":
    case "bottomRankedValues":
      return {
        type: "rankedValues",
        direction: operator === "topRankedValues" ? "top" : "bottom",
        mode: rankedMode,
        value: rankedMode === "count"
          ? Math.floor(Number(rankedValue.trim()))
          : Number(rankedValue.trim()),
      };
    case "aboveAverage":
    case "belowAverage":
    case "atOrAboveAverage":
    case "atOrBelowAverage":
      return {
        type: "averageValues",
        operator,
      };
    case "customFormula":
    {
      const formula = normalizeConditionalFormulaInputForUi(formulaValue);
      if (!formula) return null;
      return {
        type: "formula",
        formula,
      };
    }
    default:
      break;
  }

  if (isDateOperator(operator)) {
    if (isRelativeDateOperator(operator)) {
      return {
        type: "date",
        operator,
      };
    }
    const value = buildDateOperand(dateValue);
    if (value === null) return null;
    return {
      type: "date",
      operator,
      value,
    };
  }

  return null;
}

function buildRegularRuleFormat(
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

export function buildConditionalFormatRuleDraft({
  canApply,
  editingRegularFormat,
  parsedRanges,
  values,
}: BuildConditionalFormatRuleDraftArgs): ConditionalFormatRuleDraft | null {
  if (!canApply || !parsedRanges) return null;
  const condition = buildCondition(values);
  if (!condition) return null;
  const format: Partial<CellFormat> = condition.type === "colorScale"
    ? { bgColor: values.minColor }
    : condition.type === "dataBar"
      ? {}
      : buildRegularRuleFormat(values, editingRegularFormat);

  return {
    condition,
    format,
    ranges: parsedRanges,
    stopIfTrue: values.stopIfTrue,
  };
}
