import { useEffect, useMemo, useState } from "react";
import {
  type ConditionalFormatRuleReadView,
  type ConditionalFormatPivotScopeReadModel,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";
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
  allRules: readonly ConditionalFormatRuleReadView[];
  conditionalFormatSession: ConditionalFormatSessionBridge;
  getCurrentSelectionRangeText: () => string;
  rangeSeparator: string;
  pivotScopeOption: ConditionalFormatPivotScopeReadModel | null;
}

export function useConditionalFormatRuleForm({
  allRules,
  conditionalFormatSession,
  getCurrentSelectionRangeText,
  rangeSeparator,
  pivotScopeOption: activePivotScopeOption,
}: UseConditionalFormatRuleFormOptions) {
  const [formFieldValues, setFormFieldValues] = useState<ConditionalFormatRuleFormFieldValues>(() => (
    createDefaultConditionalFormatRuleFormValues({
      dateValue: dateInputValueFromDate(new Date()),
      rangeText: getCurrentSelectionRangeText(),
    })
  ));
  // The values the open form started from: the form holds a draft once its values differ from them.
  const [pristineValues, setPristineValues] = useState(formFieldValues);
  const [formMode, setFormMode] = useState<ConditionalFormatFormMode>(null);
  const [editingRuleId, setEditingRuleId] = useState<string | null>(null);
  // The rule being edited disappeared (deleted, or removed by undo) while the form held a draft.
  const [lostDraft, setLostDraft] = useState(false);
  const dirty = formMode !== null && (Object.keys(formFieldValues) as (keyof ConditionalFormatRuleFormFieldValues)[])
    .some(key => !Object.is(formFieldValues[key], pristineValues[key]));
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
  const pivotScopeOption = formFieldValues.pivotScope
    ? conditionalFormatSession.getPivotScopeReadModel(formFieldValues.pivotScope)
    : activePivotScopeOption;
  const parsedRanges = useMemo(
    () => conditionalFormatSession.parseRangeText(rangeText, rangeSeparator),
    [conditionalFormatSession, rangeSeparator, rangeText],
  );
  const editingRegularFormat = formMode === "edit"
    && editingRule
    && editingRule.condition.type !== "colorScale"
    && editingRule.condition.type !== "dataBar"
    && editingRule.condition.type !== "iconSet"
    ? editingRule.format
    : undefined;
  const {
    canApply,
    derived: formFieldDerived,
    validation: formFieldValidation,
  } = deriveConditionalFormatRuleFormState({
    editingRegularFormat,
    formulaInput: conditionalFormatSession,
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

  // A structural edit (rows or columns inserted or deleted) moves the edited rule's ranges: an Applies-to the user has
  // not changed follows the rule's current ranges, so Save never writes back the coordinates the form was opened with.
  const currentRangeText = formMode === "edit" && editingRule && !editingRule.scope
    ? conditionalFormatSession.formatRanges(editingRule.ranges, rangeSeparator) : null;
  if (currentRangeText !== null && currentRangeText !== pristineValues.rangeText) {
    const rebased = {...pristineValues, rangeText: currentRangeText};
    setPristineValues(rebased);
    if (formFieldValues.rangeText === pristineValues.rangeText) setFormFieldValues({...formFieldValues, rangeText: currentRangeText});
  }

  useEffect(() => {
    if (formMode === "edit" && editingRuleId && !editingRule) {
      setLostDraft(dirty);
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
    formulaInput: conditionalFormatSession,
    setValues: setFormFieldValues,
    values: formFieldValues,
  });

  const startFrom = (values: ConditionalFormatRuleFormFieldValues) => {
    setLostDraft(false);
    setFormFieldValues(values);
    setPristineValues(values);
  };
  const resetFormFields = () => {
    setEditingRuleId(null);
    startFrom(createDefaultConditionalFormatRuleFormValues({
      dateValue: dateInputValueFromDate(new Date()),
      rangeText: getCurrentSelectionRangeText(),
    }));
  };

  const beginEdit = (rule: ConditionalFormatRuleReadView) => {
    setFormMode("edit");
    setEditingRuleId(rule.id);
    startFrom(hydrateConditionalFormatRuleForm({
      fallbackDateValue: dateInputValueFromDate(new Date()),
      rangeSeparator,
      rule,
      sessionBridge: conditionalFormatSession,
    }));
  };
  const buildRuleDraft = () => buildConditionalFormatRuleDraft({
    canApply,
    editingRegularFormat,
    formulaInput: conditionalFormatSession,
    parsedRanges,
    values: formFieldValues,
  });

  return {
    beginEdit,
    buildRuleDraft,
    canApply,
    dirty,
    editingRuleId,
    lostDraft,
    formFields: {
      actions: formFieldActions,
      derived: formFieldDerived,
      validation: formFieldValidation,
      values: formFieldValues,
    },
    formMode,
    getReferenceTargetValue,
    parsedRanges,
    pivotScopeOption,
    referenceValues,
    resetFormFields,
    setFormMode,
    setOperator,
    setReferenceTargetValue,
  };
}
