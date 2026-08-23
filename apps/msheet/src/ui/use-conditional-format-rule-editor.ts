import type {
  CellFormat,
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
import { useUiStrings } from "./ui-i18n";

type ConditionalFormatRuleFormState = ReturnType<typeof useConditionalFormatRuleForm>;

interface UseConditionalFormatRuleEditorArgs {
  addConditionalFormatRule: (
    condition: ConditionalFormatCondition,
    format: Partial<CellFormat>,
    ranges?: SelectionRange[],
    stopIfTrue?: boolean,
    scope?: ConditionalFormatPivotScope,
  ) => boolean;
  clearReferenceTarget: () => void;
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
  ) => boolean;
}

export function useConditionalFormatRuleEditor({
  addConditionalFormatRule,
  clearReferenceTarget,
  closeRulesMenu,
  customColorCommands,
  resolveRuleFamilyOperator,
  ruleForm,
  updateConditionalFormatRule,
}: UseConditionalFormatRuleEditorArgs) {
  const { t } = useUiStrings();
  const formFields = ruleForm.formFields;
  const operator = formFields.values.operator;
  const formTitle = ruleForm.formMode === "edit"
    ? t("conditionalFormat.editRule")
    : t("conditionalFormat.newRule");

  function resetFormFields() {
    ruleForm.resetFormFields();
    clearReferenceTarget();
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
    clearReferenceTarget();
    ruleForm.beginEdit(rule);
  };

  const submitRule = () => {
    const draft = ruleForm.buildRuleDraft();
    if (!draft) return;

    if (ruleForm.formMode === "edit" && ruleForm.editingRuleId) {
      const updated = updateConditionalFormatRule(
        ruleForm.editingRuleId,
        draft.condition,
        draft.format,
        draft.ranges,
        draft.stopIfTrue,
        draft.scope,
      );
      if (updated) {
        closeForm();
      }
      return;
    }

    const added = addConditionalFormatRule(
      draft.condition,
      draft.format,
      draft.ranges,
      draft.stopIfTrue,
      draft.scope,
    );
    if (added) {
      closeForm();
    }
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
    beginEdit,
    closeForm,
    formActions,
    formTitle,
    openNewForm,
    submitRule,
  };
}
