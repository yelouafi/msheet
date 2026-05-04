import { useMemo } from "react";
import {
  type CellFormat,
  type ConditionalFormatRule,
} from "./spreadsheet-ui-session";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  formatConditionalFormatRanges,
  getConditionalFormatFormulaArgumentSeparator,
} from "../store/conditional-format-helpers";
import { useUiStrings } from "./ui-i18n";
import {
  EMPTY_RULES,
  type ColorScaleStopType,
  type ConditionalFormatConditionOption,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import { ConditionalFormatRulesList } from "./conditional-format-rules-list";
import { useConditionalFormatPanelStoreBridge } from "./use-conditional-format-panel-store-bridge";
import { useConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import { useConditionalFormatRuleOptions } from "./use-conditional-format-rule-options";
import { useConditionalFormatRulesPanel } from "./use-conditional-format-rules-panel";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

export function ConditionalFormatPanel({ onClose }: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((s) => s.currencySymbol);
  const allRules = useSpreadsheetStore(
    (s) => s.sheets[s.activeSheetId]?.conditionalFormats ?? EMPTY_RULES,
  );
  const addConditionalFormatRule = useSpreadsheetStore((s) => s.addConditionalFormatRule);
  const updateConditionalFormatRule = useSpreadsheetStore((s) => s.updateConditionalFormatRule);
  const duplicateConditionalFormatRule = useSpreadsheetStore((s) => s.duplicateConditionalFormatRule);
  const deleteConditionalFormatRule = useSpreadsheetStore((s) => s.deleteConditionalFormatRule);
  const clearSelectedConditionalFormatRules = useSpreadsheetStore((s) => s.clearSelectedConditionalFormatRules);
  const clearAllConditionalFormatRules = useSpreadsheetStore((s) => s.clearAllConditionalFormatRules);
  const moveConditionalFormatRule = useSpreadsheetStore((s) => s.moveConditionalFormatRule);
  const setConditionalFormatInputRefs = useSpreadsheetStore((s) => s.setConditionalFormatInputRefs);
  const customColorsKey = useSpreadsheetStore((s) => s.customColors.join("\0"));
  const rememberCustomColor = useSpreadsheetStore((s) => s.rememberCustomColor);
  const conditionalFormatStore = useConditionalFormatPanelStoreBridge();
  const getCurrentSelectionRanges = conditionalFormatStore.getCurrentSelectionRanges;
  const rangeSeparator = getConditionalFormatFormulaArgumentSeparator();
  const getCurrentSelectionRangeText = () => (
    formatConditionalFormatRanges(getCurrentSelectionRanges(), rangeSeparator)
  );
  const ruleForm = useConditionalFormatRuleForm({
    allRules,
    getCurrentSelectionRangeText,
    rangeSeparator,
  });
  const formFields = ruleForm.formFields;
  const operator = formFields.values.operator;
  const {
    formRuleOptions,
    getRuleSummary,
    resolveRuleFamilyOperator,
  } = useConditionalFormatRuleOptions({
    dateOrderPreference,
    locale,
    operator,
  });
  const {
    closeRulesMenu,
    handleClearAllRules,
    handleClearSelectedRules,
    handleRuleScopeChange,
    ruleScope,
    rulesMenuAvailability,
    rulesMenuOpen,
    rulesMenuRef,
    toggleRulesMenu,
    visibleRules,
  } = useConditionalFormatRulesPanel({
    allRules,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    conditionalFormatStore,
    getCurrentSelectionRanges,
    onClearAllRulesCleared: closeForm,
  });
  const customColors = useMemo(
    () => (customColorsKey === "" ? [] : customColorsKey.split("\0")),
    [customColorsKey],
  );
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    referenceInputClass,
    registerReferenceInput,
  } = useConditionalFormatReferenceEditing({
    conditionalFormatStore,
    formMode: ruleForm.formMode,
    getCurrentSelectionRanges,
    getReferenceTargetValue: ruleForm.getReferenceTargetValue,
    parsedRanges: ruleForm.parsedRanges,
    rangeSeparator,
    referenceValues: ruleForm.referenceValues,
    setConditionalFormatInputRefs,
    setRangeText: formFields.actions.setRangeText,
    setReferenceTargetValue: ruleForm.setReferenceTargetValue,
  });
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

  const selectColorScaleStopType = (
    target: "min" | "mid" | "max",
    stopType: ColorScaleStopType,
  ) => {
    clearReferenceTarget();
    formFields.actions.selectColorScaleStopType(target, stopType);
  };

  const beginEdit = (rule: ConditionalFormatRule) => {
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
    );
    if (added) {
      closeForm();
    }
  };

  const formValues = {
    ...formFields.values,
    customColors,
  };
  const formatSettings = {
    currencySymbol,
    dateOrderPreference,
    decimalSeparator,
    functionLanguage,
    locale,
    thousandsSeparator,
  };
  const referenceEditing = {
    clearReferenceTarget,
    focusReferenceTarget,
    getReferenceInputClass: referenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
  };
  const formActions = {
    ...formFields.actions,
    onRememberCustomColor: rememberCustomColor,
    selectColorScaleStopType,
    selectRuleFamily,
    selectRuleOperator,
    toggleHorizontalAlign,
    toggleVerticalAlign,
  };

  return (
    <aside
      role="complementary"
      aria-label={t("conditionalFormat.title")}
      className="flex w-[340px] shrink-0 flex-col border-l border-gray-300 bg-white"
    >
      <div className="flex h-[45px] items-center justify-between border-b border-gray-200 px-4">
        <h2 className="text-[15px] font-semibold text-gray-900">
          {t("conditionalFormat.title")}
        </h2>
        <button
          type="button"
          className="rounded-md px-2 py-1 text-[13px] text-gray-500 hover:bg-gray-100"
          onClick={onClose}
          aria-label={t("conditionalFormat.close")}
        >
          {t("conditionalFormat.close")}
        </button>
      </div>
      <div className="flex flex-1 flex-col overflow-y-auto">
        <ConditionalFormatRulesList
          allRules={allRules}
          visibleRules={visibleRules}
          selectedRuleId={ruleForm.formMode === "edit" ? ruleForm.editingRuleId : null}
          ruleScope={ruleScope}
          rangeSeparator={rangeSeparator}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuRef={rulesMenuRef}
          getRuleSummary={getRuleSummary}
          onNewRule={openNewForm}
          onToggleRulesMenu={toggleRulesMenu}
          onClearSelectedRules={handleClearSelectedRules}
          onClearAllRules={handleClearAllRules}
          onRuleScopeChange={handleRuleScopeChange}
          onEditRule={beginEdit}
          onMoveRule={moveConditionalFormatRule}
          onDuplicateRule={duplicateConditionalFormatRule}
          onDeleteRule={deleteConditionalFormatRule}
        />
        {ruleForm.formMode ? (
          <form
            className="mt-auto border-t border-gray-200 px-4 py-4"
            onSubmit={(event) => {
              event.preventDefault();
              submitRule();
            }}
          >
          <div className="mb-3 flex items-center justify-between">
            <h3 className="text-[13px] font-semibold text-gray-800">
              {formTitle}
            </h3>
            {ruleForm.formMode === "edit" ? (
              <button
                type="button"
                className="rounded-md px-2 py-1 text-[12px] text-gray-600 hover:bg-gray-100"
                onClick={closeForm}
              >
                {t("conditionalFormat.cancelEdit")}
              </button>
            ) : null}
          </div>
          <ConditionalFormatRuleFormFields
            actions={formActions}
            derived={formFields.derived}
            formatSettings={formatSettings}
            referenceEditing={referenceEditing}
            ruleOptions={formRuleOptions}
            validation={formFields.validation}
            values={formValues}
          />
          <div className="flex justify-end gap-2 pt-5">
            <button
              type="button"
              className="rounded-md px-3 py-1.5 text-[13px] text-gray-600 hover:bg-gray-100"
              onClick={closeForm}
            >
              {t("conditionalFormat.cancel")}
            </button>
            <button
              type="submit"
              className="rounded-md bg-blue-600 px-3 py-1.5 text-[13px] font-medium text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
              disabled={!ruleForm.canApply}
            >
              {ruleForm.formMode === "edit" ? t("conditionalFormat.saveRule") : t("conditionalFormat.addRule")}
            </button>
          </div>
          </form>
        ) : null}
      </div>
    </aside>
  );
}
