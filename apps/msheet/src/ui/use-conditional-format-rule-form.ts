import { type SetStateAction, useEffect, useMemo, useState } from "react";
import {
  type CellFormat,
  type ConditionalFormatRule,
} from "./spreadsheet-ui-session";
import { parseConditionalFormatRangeText } from "../store/conditional-format-helpers";
import {
  dateInputValueFromDate,
  isFormulaOperandInput,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
} from "./conditional-format-panel-model";
import {
  buildConditionalFormatRuleDraft,
  type ConditionalFormatRuleDraftValues,
} from "./conditional-format-rule-draft";
import { deriveConditionalFormatRuleFormState } from "./conditional-format-rule-form-derived";
import { hydrateConditionalFormatRuleForm } from "./conditional-format-rule-form-hydration";
import { createDefaultConditionalFormatRuleFormValues } from "./conditional-format-rule-form-state";
import type { ConditionalFormatRuleFormActions } from "./conditional-format-rule-form-fields";

export type ConditionalFormatFormMode = "new" | "edit" | null;

type ConditionalFormatRuleFormFieldValues = ConditionalFormatRuleDraftValues;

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
  const [formFieldValues, setFormFieldValues] = useState<ConditionalFormatRuleFormFieldValues>(() => (
    createDefaultConditionalFormatRuleFormValues({
      dateValue: dateInputValueFromDate(new Date()),
      rangeText: getCurrentSelectionRangeText(),
    })
  ));
  const [formMode, setFormMode] = useState<ConditionalFormatFormMode>(null);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  const {
    dateValue,
    formulaValue,
    maxStopValue,
    midStopValue,
    minStopValue,
    rangeText,
    textValue,
    threshold,
    threshold2,
  } = formFieldValues;

  const editingRule = formMode === "edit" && editingRuleId
    ? allRules.find((rule) => rule.id === editingRuleId)
    : null;
  const parsedRanges = useMemo(
    () => parseConditionalFormatRangeText(rangeText, rangeSeparator),
    [rangeSeparator, rangeText],
  );
  const editingRegularFormat = formMode === "edit"
    && editingRule
    && editingRule.condition.type !== "colorScale"
    && editingRule.condition.type !== "dataBar"
    ? editingRule.format
    : undefined;
  const {
    canApply,
    derived: formFieldDerived,
    validation: formFieldValidation,
  } = deriveConditionalFormatRuleFormState({
    editingRegularFormat,
    parsedRanges,
    values: formFieldValues,
  });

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

  const setFormFieldValue = <K extends keyof ConditionalFormatRuleFormFieldValues>(
    key: K,
    value: SetStateAction<ConditionalFormatRuleFormFieldValues[K]>,
  ) => {
    setFormFieldValues((current) => {
      const nextValue = typeof value === "function"
        ? (value as (currentValue: ConditionalFormatRuleFormFieldValues[K]) => ConditionalFormatRuleFormFieldValues[K])(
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
  const setMaxColor = (value: string) => setFormFieldValue("maxColor", value);
  const setMaxStopType = (value: ColorScaleStopType) => setFormFieldValue("maxStopType", value);
  const setMaxStopValue = (value: SetStateAction<string>) => setFormFieldValue("maxStopValue", value);
  const setMidColor = (value: string) => setFormFieldValue("midColor", value);
  const setMidStopType = (value: ColorScaleStopType) => setFormFieldValue("midStopType", value);
  const setMidStopValue = (value: SetStateAction<string>) => setFormFieldValue("midStopValue", value);
  const setMinColor = (value: string) => setFormFieldValue("minColor", value);
  const setMinStopType = (value: ColorScaleStopType) => setFormFieldValue("minStopType", value);
  const setMinStopValue = (value: SetStateAction<string>) => setFormFieldValue("minStopValue", value);
  const setOperator = (value: ConditionalFormatConditionOption) => setFormFieldValue("operator", value);
  const setRangeText = (value: string) => setFormFieldValue("rangeText", value);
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
  const setWrapStyle = (value: ConditionalFormatRuleFormFieldValues["wrapStyle"]) => {
    setFormFieldValue("wrapStyle", value);
  };

  const resetFormFields = () => {
    setEditingRuleId(null);
    setFormFieldValues(createDefaultConditionalFormatRuleFormValues({
      dateValue: dateInputValueFromDate(new Date()),
      rangeText: getCurrentSelectionRangeText(),
    }));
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
    setFormFieldValues((current) => ({
      ...current,
      horizontalAlign: current.horizontalAlign === nextAlign ? undefined : nextAlign,
    }));
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    setFormFieldValues((current) => ({
      ...current,
      verticalAlign: current.verticalAlign === nextAlign ? undefined : nextAlign,
    }));
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
    setFormMode("edit");
    setEditingRuleId(rule.id);
    setFormFieldValues(hydrateConditionalFormatRuleForm({
      fallbackDateValue: dateInputValueFromDate(new Date()),
      rangeSeparator,
      rule,
    }));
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
  const buildRuleDraft = () => buildConditionalFormatRuleDraft({
    canApply,
    editingRegularFormat,
    parsedRanges,
    values: formFieldValues,
  });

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
