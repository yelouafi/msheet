import {useEffect, useRef, useState} from "react";
import type {DisplayLanguageSetting} from "./display-language";
import type {
  ConcreteCellFormat as CellFormat,
  ConditionalFormatCondition,
  ConditionalFormatPivotScope,
  ConditionalFormatRuleReadView,
  SelectionRange,
  SpreadsheetCustomColorCommand,
} from "./spreadsheet-ui-session";
import type {
  ConditionalFormatConditionOption,
  RulePickerGroupId,
} from "./conditional-format-rule-options";
import type { ConditionalFormatRuleFormActions } from "./conditional-format-rule-form-contract";
import type { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import {getUiStrings} from "./ui-messages";

type ConditionalFormatRuleFormState = ReturnType<typeof useConditionalFormatRuleForm>;

interface UseConditionalFormatRuleEditorArgs {
  displayLanguage?: DisplayLanguageSetting;
  addConditionalFormatRule: (
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ) => boolean | Promise<boolean>;
  clearReferenceTarget: () => void;
  /** The form starts over: an active grid pick into one of its fields ends without a reference. */
  cancelReferencePick: () => void;
  closeRulesMenu: () => void;
  customColorCommands: {
    createRememberCustomColorCommand: (color: string) => SpreadsheetCustomColorCommand;
    dispatchCommand: (command: SpreadsheetCustomColorCommand) => boolean;
  };
  resolveRuleFamilyOperator: (
    groupId: RulePickerGroupId,
  ) => ConditionalFormatConditionOption | null;
  ruleForm: ConditionalFormatRuleFormState;
  updateConditionalFormatRule: (
    ruleId: string,
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ) => boolean | Promise<boolean>;
}

export function useConditionalFormatRuleEditor({
  displayLanguage,
  addConditionalFormatRule,
  clearReferenceTarget,
  cancelReferencePick,
  closeRulesMenu,
  customColorCommands,
  resolveRuleFamilyOperator,
  ruleForm,
  updateConditionalFormatRule,
}: UseConditionalFormatRuleEditorArgs) {
  const {t} = getUiStrings(displayLanguage);
  const [pending, setPending] = useState(false), [submitFailed, setSubmitFailed] = useState(false);
  const busy = useRef(false), epoch = useRef(0), mounted = useRef(true);
  useEffect(() => {mounted.current = true; return () => {mounted.current = false; epoch.current++;};}, []);
  const formFields = ruleForm.formFields;
  const operator = formFields.values.operator;
  const formTitle = ruleForm.formMode === "edit"
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  function resetFormFields() {
    epoch.current++; setSubmitFailed(false);
    ruleForm.resetFormFields();
    cancelReferencePick();
    closeRulesMenu();
  }

  function openNewForm() {
    resetFormFields();
    ruleForm.setFormMode("new");
  }

  function closeForm() {
    ruleForm.setFormMode(null);
    resetFormFields();
  }

  const selectRuleOperator = (nextOperator: ConditionalFormatConditionOption) => {
    clearReferenceTarget();
    ruleForm.setOperator(nextOperator);
  };

  const selectRuleFamily = (groupId: RulePickerGroupId) => {
    const nextOperator = resolveRuleFamilyOperator(groupId);
    if (!nextOperator) return;
    if (nextOperator === operator) {
      clearReferenceTarget();
      return;
    }
    selectRuleOperator(nextOperator);
  };

  const toggleHorizontalAlign = (nextAlign: NonNullable<CellFormat["align"]>) => {
    clearReferenceTarget();
    formFields.actions.toggleHorizontalAlign(nextAlign);
  };

  const toggleVerticalAlign = (nextAlign: NonNullable<CellFormat["verticalAlign"]>) => {
    clearReferenceTarget();
    formFields.actions.toggleVerticalAlign(nextAlign);
  };

  const selectColorScaleStopType: ConditionalFormatRuleFormActions["selectColorScaleStopType"] = (
    target,
    stopType,
  ) => {
    clearReferenceTarget();
    formFields.actions.selectColorScaleStopType(target, stopType);
  };

  const beginEdit = (rule: ConditionalFormatRuleReadView) => {
    epoch.current++; setSubmitFailed(false);
    cancelReferencePick();
    ruleForm.beginEdit(rule);
  };

  const submitRule = () => {
    if (busy.current) return;
    const draft = ruleForm.buildRuleDraft();
    if (!draft) return;
    busy.current = true; setPending(true); setSubmitFailed(false);
    const request = ++epoch.current;
    const current = () => mounted.current && request === epoch.current;
    const finish = (accepted: boolean) => {
      if (current()) {
        if (accepted) closeForm();
        else setSubmitFailed(true);
      }
    };
    const release = () => {busy.current = false; if (mounted.current) setPending(false);};
    try {
      const result = ruleForm.formMode === "edit" && ruleForm.editingRuleId
        ? updateConditionalFormatRule(ruleForm.editingRuleId, draft.condition, draft.format, draft.ranges, draft.stopIfTrue, draft.scope)
        : addConditionalFormatRule(draft.condition, draft.format, draft.ranges, draft.stopIfTrue, draft.scope);
      if (typeof result === "boolean") {finish(result); release();}
      else void result.then(finish, () => finish(false)).finally(release);
    } catch {finish(false); release();}
  };

  const rememberCustomColor = (color: string) => {
    customColorCommands.dispatchCommand(
      customColorCommands.createRememberCustomColorCommand(color),
    );
  };

  const formActions: ConditionalFormatRuleFormActions = {
    ...formFields.actions,
    onRememberCustomColor: rememberCustomColor,
    selectColorScaleStopType,
    selectRuleFamily,
    selectRuleOperator,
    toggleHorizontalAlign,
    toggleVerticalAlign,
  };

  return {
    pending,
    submitFailed,
    beginEdit,
    closeForm,
    formActions,
    formTitle,
    openNewForm,
    submitRule,
  };
}
