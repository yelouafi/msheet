import type { Dispatch, SetStateAction } from "react";
import type { CellFormat } from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
import { isFormulaOperandInput } from "./conditional-format-operand-input";
import type { ConditionalFormatConditionOption } from "./conditional-format-rule-options";
import type { ConditionalFormatReferenceTarget } from "./conditional-format-reference-target";
import type { ColorScaleStopType } from "./conditional-format-visual-model";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft";
import type { ConditionalFormatRuleFormActions } from "./conditional-format-rule-form-contract";

export type ConditionalFormatRuleFormFieldActions = Omit<
  ConditionalFormatRuleFormActions,
  "onRememberCustomColor" | "selectRuleFamily" | "selectRuleOperator"
>;

interface CreateConditionalFormatRuleFormActionsArgs {
  formulaInput: ConditionalFormatFormulaInputService;
  setValues: Dispatch<SetStateAction<ConditionalFormatRuleDraftValues>>;
  values: ConditionalFormatRuleDraftValues;
}

export function createConditionalFormatRuleFormActions({
  formulaInput,
  setValues,
  values,
}: CreateConditionalFormatRuleFormActionsArgs) {
  const setFormFieldValue = <K extends keyof ConditionalFormatRuleDraftValues>(
    key: K,
    value: SetStateAction<ConditionalFormatRuleDraftValues[K]>,
  ) => {
    setValues((current) => {
      const nextValue = typeof value === "function"
        ? (value as (currentValue: ConditionalFormatRuleDraftValues[K]) => ConditionalFormatRuleDraftValues[K])(
            current[key],
          )
        : value;
      return { ...current, [key]: nextValue };
    });
  };
  const setColorScaleStops = (value: SetStateAction<"2" | "3">) => {
    setFormFieldValue("colorScaleStops", value);
  };
  const setDataBarAxisColor = (value: string) => setFormFieldValue("dataBarAxisColor", value);
  const setDataBarColor = (value: string) => setFormFieldValue("dataBarColor", value);
  const setDataBarNegativeColor = (value: string) => setFormFieldValue("dataBarNegativeColor", value);
  const setDataBarShowValue = (value: boolean) => setFormFieldValue("dataBarShowValue", value);
  const setDateValue = (value: string) => setFormFieldValue("dateValue", value);
  const setDisplayFormat = (value: string | undefined) => setFormFieldValue("displayFormat", value);
  const setFillColor = (value: string | undefined) => setFormFieldValue("fillColor", value);
  const setFontFamily = (value: string | undefined) => setFormFieldValue("fontFamily", value);
  const setFontSize = (value: number | undefined) => setFormFieldValue("fontSize", value);
  const setFormulaValue = (value: string) => setFormFieldValue("formulaValue", value);
  const setIconSet = (value: ConditionalFormatRuleDraftValues["iconSet"]) => setFormFieldValue("iconSet", value);
  const setIconSetReverse = (value: boolean) => setFormFieldValue("iconSetReverse", value);
  const setIconSetShowValue = (value: boolean) => setFormFieldValue("iconSetShowValue", value);
  const setMaxColor = (value: string) => setFormFieldValue("maxColor", value);
  const setMaxStopType = (value: ColorScaleStopType) => setFormFieldValue("maxStopType", value);
  const setMaxStopValue = (value: SetStateAction<string>) => setFormFieldValue("maxStopValue", value);
  const setMidColor = (value: string) => setFormFieldValue("midColor", value);
  const setMidStopType = (value: ColorScaleStopType) => setFormFieldValue("midStopType", value);
  const setMidStopValue = (value: SetStateAction<string>) => setFormFieldValue("midStopValue", value);
  const setMinColor = (value: string) => setFormFieldValue("minColor", value);
  const setMinStopType = (value: ColorScaleStopType) => setFormFieldValue("minStopType", value);
  const setMinStopValue = (value: SetStateAction<string>) => setFormFieldValue("minStopValue", value);
  const setOperator = (value: ConditionalFormatConditionOption) => {
    setValues((current) => value === "iconSet"
      ? {
          ...current,
          operator: value,
          minStopType: ["number", "percent", "percentile", "formula"].includes(current.minStopType)
            ? current.minStopType
            : "percent",
          minStopValue: current.minStopValue || "33",
          maxStopType: ["number", "percent", "percentile", "formula"].includes(current.maxStopType)
            ? current.maxStopType
            : "percent",
          maxStopValue: current.maxStopValue || "67",
        }
      : { ...current, operator: value });
  };
  const setRangeText = (value: string) => setFormFieldValue("rangeText", value);
  const setPivotScope = (value: ConditionalFormatRuleDraftValues["pivotScope"]) => {
    setFormFieldValue("pivotScope", value);
  };
  const setRankedMode = (value: "count" | "percent") => setFormFieldValue("rankedMode", value);
  const setRankedValue = (value: string) => setFormFieldValue("rankedValue", value);
  const setStopIfTrue = (value: boolean) => setFormFieldValue("stopIfTrue", value);
  const setStyleBold = (value: SetStateAction<boolean>) => setFormFieldValue("styleBold", value);
  const setStyleItalic = (value: SetStateAction<boolean>) => setFormFieldValue("styleItalic", value);
  const setStyleStrikethrough = (value: SetStateAction<boolean>) => {
    setFormFieldValue("styleStrikethrough", value);
  };
  const setStyleUnderline = (value: SetStateAction<boolean>) => setFormFieldValue("styleUnderline", value);
  const setTextColor = (value: string | undefined) => setFormFieldValue("textColor", value);
  const setTextValue = (value: string) => setFormFieldValue("textValue", value);
  const setThreshold = (value: string) => setFormFieldValue("threshold", value);
  const setThreshold2 = (value: string) => setFormFieldValue("threshold2", value);
  const setWrapStyle = (value: ConditionalFormatRuleDraftValues["wrapStyle"]) => {
    setFormFieldValue("wrapStyle", value);
  };

  const getReferenceTargetValue = (target: ConditionalFormatReferenceTarget): string => {
    switch (target) {
      case "applyRange":
        return values.rangeText;
      case "threshold":
        return values.threshold;
      case "threshold2":
        return values.threshold2;
      case "textValue":
        return values.textValue;
      case "dateValue":
        return values.dateValue;
      case "formulaValue":
        return values.formulaValue;
      case "minStopValue":
        return values.minStopValue;
      case "midStopValue":
        return values.midStopValue;
      case "maxStopValue":
        return values.maxStopValue;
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
        if (
          values.operator !== "iconSet"
          && isFormulaOperandInput(value.trim(), formulaInput)
        ) {
          setMinStopType("formula");
        }
        setMinStopValue(value);
        return;
      case "midStopValue":
        if (
          values.operator !== "iconSet"
          && isFormulaOperandInput(value.trim(), formulaInput)
        ) {
          setMidStopType("formula");
        }
        setMidStopValue(value);
        return;
      case "maxStopValue":
        if (
          values.operator !== "iconSet"
          && isFormulaOperandInput(value.trim(), formulaInput)
        ) {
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
      setValue((value) => isFormulaOperandInput(value.trim(), formulaInput) ? value : "=");
      return;
    }
    if (stopType === "number") {
      setValue((value) => {
        const trimmed = value.trim();
        if (
          values.operator === "iconSet"
          && isFormulaOperandInput(trimmed, formulaInput)
        ) {
          return value;
        }
        return Number.isFinite(Number(trimmed)) ? value : "0";
      });
      return;
    }
    if (stopType === "percent" || stopType === "percentile") {
      setValue((value) => {
        if (
          values.operator === "iconSet"
          && isFormulaOperandInput(value.trim(), formulaInput)
        ) {
          return value;
        }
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
    setValues((current) => ({
      ...current,
      horizontalAlign: current.horizontalAlign === nextAlign ? undefined : nextAlign,
    }));
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    setValues((current) => ({
      ...current,
      verticalAlign: current.verticalAlign === nextAlign ? undefined : nextAlign,
    }));
  };

  const actions: ConditionalFormatRuleFormFieldActions = {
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
    setIconSet,
    setIconSetReverse,
    setIconSetShowValue,
    setMaxColor,
    setMaxStopValue,
    setMidColor,
    setMidStopValue,
    setMinColor,
    setMinStopValue,
    setRankedMode,
    setRankedValue,
    setRangeText,
    setPivotScope,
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
    actions,
    getReferenceTargetValue,
    setOperator,
    setReferenceTargetValue,
  };
}
