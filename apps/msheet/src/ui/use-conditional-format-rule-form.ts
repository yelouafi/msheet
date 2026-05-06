import { useEffect, useMemo, useState } from "react";
import { type ConditionalFormatRule } from "./spreadsheet-ui-session";
import { parseConditionalFormatRangeText } from "../store/conditional-format-helpers";
import { dateInputValueFromDate } from "./conditional-format-operand-input";
import {
  buildConditionalFormatRuleDraft,
  type ConditionalFormatRuleDraftValues,
} from "./conditional-format-rule-draft";
import { createConditionalFormatRuleFormActions } from "./conditional-format-rule-form-actions";
import { deriveConditionalFormatRuleFormState } from "./conditional-format-rule-form-derived";
import { hydrateConditionalFormatRuleForm } from "./conditional-format-rule-form-hydration";
import { createDefaultConditionalFormatRuleFormValues } from "./conditional-format-rule-form-state";

export type ConditionalFormatFormMode = "new" | "edit" | null;

type ConditionalFormatRuleFormFieldValues = ConditionalFormatRuleDraftValues;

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

  const {
    actions: formFieldActions,
    getReferenceTargetValue,
    setOperator,
    setReferenceTargetValue,
  } = createConditionalFormatRuleFormActions({
    setValues: setFormFieldValues,
    values: formFieldValues,
  });

  const resetFormFields = () => {
    setEditingRuleId(null);
    setFormFieldValues(createDefaultConditionalFormatRuleFormValues({
      dateValue: dateInputValueFromDate(new Date()),
      rangeText: getCurrentSelectionRangeText(),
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
