import { useEffect, useMemo, useState } from "react";
import {
  type CellFormat,
  type CellWrapStyle,
  type ConditionalFormatColorScaleStop,
  type ConditionalFormatCondition,
  type ConditionalFormatDataBarStop,
  type ConditionalFormatFormulaOperand,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatRule,
  type ConditionalFormatTextOperand,
  type SelectionRange,
} from "./spreadsheet-ui-session";
import { parseConditionalFormatRangeText } from "../store/conditional-format-helpers";
import {
  DEFAULT_COLOR_SCALE_MAX_COLOR,
  DEFAULT_COLOR_SCALE_MID_COLOR,
  DEFAULT_COLOR_SCALE_MIN_COLOR,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  DEFAULT_FILL_COLOR,
  DEFAULT_TEXT_COLOR,
  dateInputValueFromDate,
  formatColorScaleStopValue,
  formatDateOperandForInput,
  formatNumberOperandForInput,
  formatRuleRanges,
  formatTextOperandForInput,
  getColorScaleStopType,
  hasExplicitFalseTextStyle,
  hasPreservedRegularStyleOutput,
  isCellValueOperator,
  isDateOperator,
  isFormulaOperandInput,
  isFormulaOperator,
  isRankedValueOperator,
  isRelativeDateOperator,
  isTextOperator,
  isTwoValueOperator,
  isValidColorScaleStopInput,
  isValidDateOperandInput,
  isValidNumberOperandInput,
  isValidRankedValueInput,
  isValidTextOperandInput,
  localizeConditionalFormulaForUi,
  mapTextConditionOption,
  mapTextOperatorToConditionOption,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
  shouldShowOperandError,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
} from "./conditional-format-panel-model";
import type {
  ConditionalFormatRuleFormActions,
  ConditionalFormatRuleFormDerived,
  ConditionalFormatRuleFormValidation,
  ConditionalFormatRuleFormValues,
} from "./conditional-format-rule-form-fields";

export type ConditionalFormatFormMode = "new" | "edit" | null;

type ConditionalFormatRuleFormFieldValues = Omit<
  ConditionalFormatRuleFormValues,
  "customColors"
>;

type ConditionalFormatRuleFormFieldActions = Omit<
  ConditionalFormatRuleFormActions,
  "onRememberCustomColor" | "selectRuleFamily" | "selectRuleOperator"
>;

interface UseConditionalFormatRuleFormOptions {
  allRules: ConditionalFormatRule[];
  getCurrentSelectionRangeText: () => string;
  rangeSeparator: string;
}

export function useConditionalFormatRuleForm({
  allRules,
  getCurrentSelectionRangeText,
  rangeSeparator,
}: UseConditionalFormatRuleFormOptions) {
  const [operator, setOperator] = useState<ConditionalFormatConditionOption>("greaterThan");
  const [threshold, setThreshold] = useState("0");
  const [threshold2, setThreshold2] = useState("0");
  const [textValue, setTextValue] = useState("");
  const [formulaValue, setFormulaValue] = useState("=");
  const [dateValue, setDateValue] = useState(() => dateInputValueFromDate(new Date()));
  const [fillColor, setFillColor] = useState<string | undefined>(DEFAULT_FILL_COLOR);
  const [textColor, setTextColor] = useState<string | undefined>(DEFAULT_TEXT_COLOR);
  const [styleBold, setStyleBold] = useState(false);
  const [styleItalic, setStyleItalic] = useState(false);
  const [styleUnderline, setStyleUnderline] = useState(false);
  const [styleStrikethrough, setStyleStrikethrough] = useState(false);
  const [fontFamily, setFontFamily] = useState<string | undefined>(undefined);
  const [fontSize, setFontSize] = useState<number | undefined>(undefined);
  const [wrapStyle, setWrapStyle] = useState<CellWrapStyle | undefined>(undefined);
  const [displayFormat, setDisplayFormat] = useState<string | undefined>(undefined);
  const [horizontalAlign, setHorizontalAlign] = useState<CellFormat["align"] | undefined>(undefined);
  const [verticalAlign, setVerticalAlign] = useState<CellFormat["verticalAlign"] | undefined>(undefined);
  const [stopIfTrue, setStopIfTrue] = useState(false);
  const [minColor, setMinColor] = useState(DEFAULT_COLOR_SCALE_MIN_COLOR);
  const [midColor, setMidColor] = useState(DEFAULT_COLOR_SCALE_MID_COLOR);
  const [maxColor, setMaxColor] = useState(DEFAULT_COLOR_SCALE_MAX_COLOR);
  const [dataBarColor, setDataBarColor] = useState(DEFAULT_DATA_BAR_COLOR);
  const [dataBarNegativeColor, setDataBarNegativeColor] = useState(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
  const [dataBarAxisColor, setDataBarAxisColor] = useState(DEFAULT_DATA_BAR_AXIS_COLOR);
  const [dataBarShowValue, setDataBarShowValue] = useState(true);
  const [colorScaleStops, setColorScaleStops] = useState<"2" | "3">("2");
  const [minStopType, setMinStopType] = useState<ColorScaleStopType>("min");
  const [minStopValue, setMinStopValue] = useState("");
  const [midStopType, setMidStopType] = useState<ColorScaleStopType>("mid");
  const [midStopValue, setMidStopValue] = useState("");
  const [maxStopType, setMaxStopType] = useState<ColorScaleStopType>("max");
  const [maxStopValue, setMaxStopValue] = useState("");
  const [rankedValue, setRankedValue] = useState("10");
  const [rankedMode, setRankedMode] = useState<"count" | "percent">("count");
  const [rangeText, setRangeText] = useState(getCurrentSelectionRangeText);
  const [formMode, setFormMode] = useState<ConditionalFormatFormMode>(null);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);

  const editingRule = formMode === "edit" && editingRuleId
    ? allRules.find((rule) => rule.id === editingRuleId)
    : null;
  const parsedRanges = useMemo(
    () => parseConditionalFormatRangeText(rangeText, rangeSeparator),
    [rangeSeparator, rangeText],
  );
  const needsNumericValue = isCellValueOperator(operator);
  const needsSecondThreshold = isCellValueOperator(operator) && isTwoValueOperator(operator);
  const needsTextValue = isTextOperator(operator);
  const needsFormulaValue = isFormulaOperator(operator);
  const needsDateValue = isDateOperator(operator) && !isRelativeDateOperator(operator);
  const needsColorScale = operator === "colorScale";
  const needsDataBar = operator === "dataBar";
  const needsRankedValue = isRankedValueOperator(operator);
  const editingRegularFormat = formMode === "edit"
    && editingRule
    && editingRule.condition.type !== "colorScale"
    && editingRule.condition.type !== "dataBar"
    ? editingRule.format
    : undefined;
  const regularStyleOutputInvalid = !needsColorScale
    && !needsDataBar
    && !fillColor
    && !textColor
    && !styleBold
    && !styleItalic
    && !styleUnderline
    && !styleStrikethrough
    && !fontFamily
    && fontSize === undefined
    && !wrapStyle
    && !displayFormat
    && !horizontalAlign
    && !verticalAlign
    && !hasExplicitFalseTextStyle(editingRegularFormat)
    && !hasPreservedRegularStyleOutput(editingRegularFormat);
  const rangeInvalid = parsedRanges === null;
  const thresholdInvalid = needsNumericValue
    && !isValidNumberOperandInput(threshold);
  const threshold2Invalid = needsSecondThreshold
    && !isValidNumberOperandInput(threshold2);
  const textValueInvalid = needsTextValue
    && !isValidTextOperandInput(textValue);
  const formulaValueInvalid = needsFormulaValue
    && normalizeConditionalFormulaInputForUi(formulaValue) === null;
  const dateValueInvalid = needsDateValue
    && !isValidDateOperandInput(dateValue);
  const rankedValueInvalid = needsRankedValue && !isValidRankedValueInput(rankedValue, rankedMode);
  const minStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(minStopType, minStopValue);
  const midStopInvalid = needsColorScale
    && colorScaleStops === "3"
    && !isValidColorScaleStopInput(midStopType, midStopValue);
  const maxStopInvalid = (needsColorScale || needsDataBar)
    && !isValidColorScaleStopInput(maxStopType, maxStopValue);
  const thresholdErrorVisible = shouldShowOperandError(threshold, thresholdInvalid);
  const threshold2ErrorVisible = shouldShowOperandError(threshold2, threshold2Invalid);
  const textValueErrorVisible = shouldShowOperandError(textValue, textValueInvalid);
  const formulaValueErrorVisible = shouldShowOperandError(formulaValue, formulaValueInvalid);
  const dateValueErrorVisible = shouldShowOperandError(dateValue, dateValueInvalid);
  const canApply = !thresholdInvalid
    && !threshold2Invalid
    && !textValueInvalid
    && !formulaValueInvalid
    && !dateValueInvalid
    && !rankedValueInvalid
    && !minStopInvalid
    && !midStopInvalid
    && !maxStopInvalid
    && !regularStyleOutputInvalid
    && !rangeInvalid;

  const referenceValues = useMemo(
    () => ({
      applyRange: rangeText,
      threshold,
      threshold2,
      textValue,
      dateValue,
      formulaValue,
      minStopValue,
      midStopValue,
      maxStopValue,
    }),
    [
      dateValue,
      formulaValue,
      maxStopValue,
      midStopValue,
      minStopValue,
      rangeText,
      textValue,
      threshold,
      threshold2,
    ],
  );

  useEffect(() => {
    if (formMode === "edit" && editingRuleId && !editingRule) {
      setFormMode(null);
      setEditingRuleId(null);
    }
  }, [editingRule, editingRuleId, formMode]);

  const resetFormFields = () => {
    setEditingRuleId(null);
    setOperator("greaterThan");
    setThreshold("0");
    setThreshold2("0");
    setTextValue("");
    setFormulaValue("=");
    setDateValue(dateInputValueFromDate(new Date()));
    setRangeText(getCurrentSelectionRangeText());
    setFillColor(DEFAULT_FILL_COLOR);
    setTextColor(DEFAULT_TEXT_COLOR);
    setStyleBold(false);
    setStyleItalic(false);
    setStyleUnderline(false);
    setStyleStrikethrough(false);
    setFontFamily(undefined);
    setFontSize(undefined);
    setWrapStyle(undefined);
    setDisplayFormat(undefined);
    setHorizontalAlign(undefined);
    setVerticalAlign(undefined);
    setStopIfTrue(false);
    setMinColor(DEFAULT_COLOR_SCALE_MIN_COLOR);
    setMidColor(DEFAULT_COLOR_SCALE_MID_COLOR);
    setMaxColor(DEFAULT_COLOR_SCALE_MAX_COLOR);
    setDataBarColor(DEFAULT_DATA_BAR_COLOR);
    setDataBarNegativeColor(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
    setDataBarAxisColor(DEFAULT_DATA_BAR_AXIS_COLOR);
    setDataBarShowValue(true);
    setColorScaleStops("2");
    setMinStopType("min");
    setMinStopValue("");
    setMidStopType("mid");
    setMidStopValue("");
    setMaxStopType("max");
    setMaxStopValue("");
    setRankedValue("10");
    setRankedMode("count");
  };

  const getReferenceTargetValue = (target: ConditionalFormatReferenceTarget): string => {
    switch (target) {
      case "applyRange":
        return rangeText;
      case "threshold":
        return threshold;
      case "threshold2":
        return threshold2;
      case "textValue":
        return textValue;
      case "dateValue":
        return dateValue;
      case "formulaValue":
        return formulaValue;
      case "minStopValue":
        return minStopValue;
      case "midStopValue":
        return midStopValue;
      case "maxStopValue":
        return maxStopValue;
    }
  };

  const setReferenceTargetValue = (
    target: ConditionalFormatReferenceTarget,
    value: string,
  ) => {
    switch (target) {
      case "applyRange":
        setRangeText(value);
        return;
      case "threshold":
        setThreshold(value);
        return;
      case "threshold2":
        setThreshold2(value);
        return;
      case "textValue":
        setTextValue(value);
        return;
      case "dateValue":
        setDateValue(value);
        return;
      case "formulaValue":
        setFormulaValue(value);
        return;
      case "minStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMinStopType("formula");
        }
        setMinStopValue(value);
        return;
      case "midStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMidStopType("formula");
        }
        setMidStopValue(value);
        return;
      case "maxStopValue":
        if (isFormulaOperandInput(value.trim())) {
          setMaxStopType("formula");
        }
        setMaxStopValue(value);
        return;
    }
  };

  const selectColorScaleStopType = (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => {
    const setType = target === "min"
      ? setMinStopType
      : target === "mid"
        ? setMidStopType
        : setMaxStopType;
    const setValue = target === "min"
      ? setMinStopValue
      : target === "mid"
        ? setMidStopValue
        : setMaxStopValue;
    setType(stopType);
    if (stopType === "formula") {
      setValue((value) => isFormulaOperandInput(value.trim()) ? value : "=");
      return;
    }
    if (stopType === "number") {
      setValue((value) => Number.isFinite(Number(value.trim())) ? value : "0");
      return;
    }
    if (stopType === "percent" || stopType === "percentile") {
      setValue((value) => {
        const numericValue = Number(value.trim());
        if (Number.isFinite(numericValue) && numericValue >= 0 && numericValue <= 100) {
          return value;
        }
        return target === "min" ? "0" : target === "max" ? "100" : "50";
      });
      return;
    }
    setValue("");
  };

  const toggleHorizontalAlign = (nextAlign: NonNullable<CellFormat["align"]>) => {
    setHorizontalAlign((current) => (current === nextAlign ? undefined : nextAlign));
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    setVerticalAlign((current) => (current === nextAlign ? undefined : nextAlign));
  };

  const buildFormulaOperand = (value: string): ConditionalFormatFormulaOperand | null => {
    const formula = normalizeConditionalFormulaInputForUi(value);
    return formula ? { kind: "formula", formula } : null;
  };

  const buildNumberOperand = (value: string): ConditionalFormatNumberOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    const numericValue = Number(trimmed);
    return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
  };

  const buildTextOperand = (value: string): ConditionalFormatTextOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    return trimmed.length > 0 ? trimmed : null;
  };

  const buildDateOperand = (value: string): ConditionalFormatNumberOperand | null => {
    const trimmed = value.trim();
    if (isFormulaOperandInput(trimmed)) {
      return buildFormulaOperand(trimmed);
    }
    return parseDateInputValue(trimmed);
  };

  const buildColorScaleStop = (
    stopType: ColorScaleStopType,
    value: string,
  ): ConditionalFormatColorScaleStop | null => {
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
  };

  const buildDataBarStop = (
    stopType: ColorScaleStopType,
    value: string,
  ): ConditionalFormatDataBarStop | null => {
    if (stopType === "mid") return null;
    const stop = buildColorScaleStop(stopType, value);
    return stop && stop.type !== "mid" ? stop : null;
  };

  const buildCondition = (): ConditionalFormatCondition | null => {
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
  };

  const buildRegularRuleFormat = (): Partial<CellFormat> => {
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
  };

  const buildRuleDraft = () => {
    if (!canApply || !parsedRanges) return null;
    const condition = buildCondition();
    if (!condition) return null;
    const format: Partial<CellFormat> = condition.type === "colorScale"
      ? { bgColor: minColor }
      : condition.type === "dataBar"
        ? {}
        : buildRegularRuleFormat();

    return {
      condition,
      format,
      ranges: parsedRanges as SelectionRange[],
      stopIfTrue,
    };
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    setFormMode("edit");
    setEditingRuleId(rule.id);
    setRangeText(formatRuleRanges(rule, rangeSeparator));
    setMinColor(DEFAULT_COLOR_SCALE_MIN_COLOR);
    setMidColor(DEFAULT_COLOR_SCALE_MID_COLOR);
    setMaxColor(DEFAULT_COLOR_SCALE_MAX_COLOR);
    setDataBarColor(DEFAULT_DATA_BAR_COLOR);
    setDataBarNegativeColor(DEFAULT_DATA_BAR_NEGATIVE_COLOR);
    setDataBarAxisColor(DEFAULT_DATA_BAR_AXIS_COLOR);
    setDataBarShowValue(true);
    setColorScaleStops("2");
    setMinStopType("min");
    setMinStopValue("");
    setMidStopType("mid");
    setMidStopValue("");
    setMaxStopType("max");
    setMaxStopValue("");
    setRankedValue("10");
    setRankedMode("count");
    switch (rule.condition.type) {
      case "cellValue":
        setOperator(rule.condition.operator);
        setThreshold(formatNumberOperandForInput(rule.condition.value));
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        switch (rule.condition.operator) {
          case "between":
          case "notBetween":
            setThreshold2(formatNumberOperandForInput(rule.condition.value2));
            break;
          default:
            setThreshold2("0");
            break;
        }
        break;
      case "text":
        setOperator(mapTextOperatorToConditionOption(rule.condition.operator));
        setThreshold("0");
        setThreshold2("0");
        setTextValue(formatTextOperandForInput(rule.condition.value));
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "blank":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "error":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "duplicateValues":
        setOperator(rule.condition.operator === "duplicate" ? "duplicateValues" : "uniqueValues");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "colorScale":
        setOperator("colorScale");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setMinColor(rule.condition.minColor);
        setMidColor(rule.condition.midColor ?? DEFAULT_COLOR_SCALE_MID_COLOR);
        setMaxColor(rule.condition.maxColor);
        setColorScaleStops(rule.condition.midColor ? "3" : "2");
        setMinStopType(getColorScaleStopType(rule.condition.min, "min"));
        setMinStopValue(formatColorScaleStopValue(rule.condition.min));
        setMidStopType(getColorScaleStopType(rule.condition.mid, "mid"));
        setMidStopValue(formatColorScaleStopValue(rule.condition.mid));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max));
        break;
      case "dataBar":
        setOperator("dataBar");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setDataBarColor(rule.condition.color);
        setDataBarNegativeColor(rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR);
        setDataBarAxisColor(rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR);
        setDataBarShowValue(rule.condition.showValue !== false);
        setMinStopType(getColorScaleStopType(rule.condition.min, "min"));
        setMinStopValue(formatColorScaleStopValue(rule.condition.min));
        setMaxStopType(getColorScaleStopType(rule.condition.max, "max"));
        setMaxStopValue(formatColorScaleStopValue(rule.condition.max));
        break;
      case "rankedValues":
        setOperator(rule.condition.direction === "top" ? "topRankedValues" : "bottomRankedValues");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        setRankedValue(String(rule.condition.value));
        setRankedMode(rule.condition.mode);
        break;
      case "averageValues":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "formula":
        setOperator("customFormula");
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue(localizeConditionalFormulaForUi(rule.condition.formula));
        setDateValue(dateInputValueFromDate(new Date()));
        break;
      case "date":
        setOperator(rule.condition.operator);
        setThreshold("0");
        setThreshold2("0");
        setTextValue("");
        setFormulaValue("=");
        setDateValue("value" in rule.condition
          ? formatDateOperandForInput(rule.condition.value)
          : dateInputValueFromDate(new Date()));
        break;
    }
    setFillColor(rule.format.bgColor);
    setTextColor(rule.format.textColor);
    setStyleBold(rule.format.bold === true);
    setStyleItalic(rule.format.italic === true);
    setStyleUnderline(rule.format.underline === true);
    setStyleStrikethrough(rule.format.strikethrough === true);
    if (rule.condition.type !== "colorScale" && rule.condition.type !== "dataBar") {
      setFontFamily(rule.format.fontFamily);
      setFontSize(rule.format.fontSize);
      setWrapStyle(rule.format.wrapStyle);
      setDisplayFormat(rule.format.displayFormat);
      setHorizontalAlign(rule.format.align);
      setVerticalAlign(rule.format.verticalAlign);
    } else {
      setFontFamily(undefined);
      setFontSize(undefined);
      setWrapStyle(undefined);
      setDisplayFormat(undefined);
      setHorizontalAlign(undefined);
      setVerticalAlign(undefined);
    }
    setStopIfTrue(rule.stopIfTrue === true);
  };

  const formFieldValues: ConditionalFormatRuleFormFieldValues = {
    colorScaleStops,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    dateValue,
    displayFormat,
    fillColor,
    fontFamily,
    fontSize,
    formulaValue,
    horizontalAlign,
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
    rangeText,
    rankedMode,
    rankedValue,
    stopIfTrue,
    styleBold,
    styleItalic,
    styleStrikethrough,
    styleUnderline,
    textColor,
    textValue,
    threshold,
    threshold2,
    verticalAlign,
    wrapStyle,
  };
  const formFieldValidation: ConditionalFormatRuleFormValidation = {
    dateValueErrorVisible,
    formulaValueErrorVisible,
    maxStopInvalid,
    midStopInvalid,
    minStopInvalid,
    rangeInvalid,
    regularStyleOutputInvalid,
    textValueErrorVisible,
    threshold2ErrorVisible,
    thresholdErrorVisible,
  };
  const formFieldDerived: ConditionalFormatRuleFormDerived = {
    needsColorScale,
    needsDataBar,
    needsDateValue,
    needsFormulaValue,
    needsNumericValue,
    needsRankedValue,
    needsSecondThreshold,
    needsTextValue,
  };
  const formFieldActions: ConditionalFormatRuleFormFieldActions = {
    selectColorScaleStopType,
    setColorScaleStops,
    setDataBarAxisColor,
    setDataBarColor,
    setDataBarNegativeColor,
    setDataBarShowValue,
    setDateValue,
    setDisplayFormat,
    setFillColor,
    setFontFamily,
    setFontSize,
    setFormulaValue,
    setMaxColor,
    setMaxStopValue,
    setMidColor,
    setMidStopValue,
    setMinColor,
    setMinStopValue,
    setRankedMode,
    setRankedValue,
    setRangeText,
    setStopIfTrue,
    setStyleBold,
    setStyleItalic,
    setStyleStrikethrough,
    setStyleUnderline,
    setTextColor,
    setTextValue,
    setThreshold,
    setThreshold2,
    setWrapStyle,
    toggleHorizontalAlign,
    toggleVerticalAlign,
  };

  return {
    beginEdit,
    buildRuleDraft,
    canApply,
    editingRuleId,
    formFields: {
      actions: formFieldActions,
      derived: formFieldDerived,
      validation: formFieldValidation,
      values: formFieldValues,
    },
    formMode,
    getReferenceTargetValue,
    parsedRanges,
    referenceValues,
    resetFormFields,
    setFormMode,
    setOperator,
    setReferenceTargetValue,
  };
}
