import { useUiStrings } from "./ui-i18n";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import { ConditionalFormatRulesList } from "./conditional-format-rules-list";
import { useConditionalFormatPanelModelStoreBridge } from "./use-conditional-format-panel-model-store-bridge";
import { useConditionalFormatReferenceStoreBridge } from "./use-conditional-format-reference-store-bridge";
import { useConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import { useConditionalFormatRuleCommandStoreBridge } from "./use-conditional-format-rule-command-store-bridge";
import { useConditionalFormatRuleEditor } from "./use-conditional-format-rule-editor";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import { useConditionalFormatRuleOptions } from "./use-conditional-format-rule-options";
import { useConditionalFormatRulesPanel } from "./use-conditional-format-rules-panel";
import { useConditionalFormatSessionStoreBridge } from "./use-conditional-format-session-store-bridge";
import { useConditionalFormatSelectionStoreBridge } from "./use-conditional-format-selection-store-bridge";

interface ConditionalFormatPanelProps {
  onClose: () => void;
}

export function ConditionalFormatPanel({ onClose }: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const panelModelStore = useConditionalFormatPanelModelStoreBridge();
  const conditionalFormatSession = useConditionalFormatSessionStoreBridge();
  const ruleCommandStore = useConditionalFormatRuleCommandStoreBridge();
  const referenceStore = useConditionalFormatReferenceStoreBridge();
  const {
    allRules,
    customColors,
    formatSettings,
    rangeSeparator,
  } = panelModelStore;
  const {
    addConditionalFormatRule,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    deleteConditionalFormatRule,
    duplicateConditionalFormatRule,
    moveConditionalFormatRule,
    rememberCustomColor,
    updateConditionalFormatRule,
  } = ruleCommandStore;
  const selectionStore = useConditionalFormatSelectionStoreBridge(rangeSeparator);
  const ruleForm = useConditionalFormatRuleForm({
    allRules,
    conditionalFormatSession,
    getCurrentSelectionRangeText: selectionStore.getCurrentSelectionRangeText,
    rangeSeparator,
  });
  const formFields = ruleForm.formFields;
  const operator = formFields.values.operator;
  const {
    formRuleOptions,
    getRuleSummary,
    resolveRuleFamilyOperator,
  } = useConditionalFormatRuleOptions({
    conditionalFormatSession,
    dateOrderPreference: formatSettings.dateOrderPreference,
    locale: formatSettings.locale,
    operator,
  });
  function closeForm() {
    ruleEditor.closeForm();
  }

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
    onClearAllRulesCleared: closeForm,
    rulesIntersectRanges: conditionalFormatSession.rulesIntersectRanges,
    selectionStore,
  });
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    referenceInputClass,
    registerReferenceInput,
  } = useConditionalFormatReferenceEditing({
    conditionalFormatSession,
    formMode: ruleForm.formMode,
    getActiveSheetId: selectionStore.getActiveSheetId,
    getCurrentSelectionRanges: selectionStore.getCurrentSelectionRanges,
    getReferenceTargetValue: ruleForm.getReferenceTargetValue,
    parsedRanges: ruleForm.parsedRanges,
    rangeSeparator,
    referenceValues: ruleForm.referenceValues,
    setConditionalFormatInputRefs: referenceStore.setConditionalFormatInputRefs,
    setRangeText: formFields.actions.setRangeText,
    setReferenceTargetValue: ruleForm.setReferenceTargetValue,
    subscribeSelectionRanges: selectionStore.subscribeSelectionRanges,
  });
  const ruleEditor = useConditionalFormatRuleEditor({
    addConditionalFormatRule,
    clearReferenceTarget,
    closeRulesMenu,
    rememberCustomColor,
    resolveRuleFamilyOperator,
    ruleForm,
    updateConditionalFormatRule,
  });

  const formValues = {
    ...formFields.values,
    customColors,
  };
  const referenceEditing = {
    clearReferenceTarget,
    focusReferenceTarget,
    getReferenceInputClass: referenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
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
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuRef={rulesMenuRef}
          formatRuleRanges={(rule) => conditionalFormatSession.formatRanges(rule.ranges, rangeSeparator)}
          getRuleSummary={getRuleSummary}
          onNewRule={ruleEditor.openNewForm}
          onToggleRulesMenu={toggleRulesMenu}
          onClearSelectedRules={handleClearSelectedRules}
          onClearAllRules={handleClearAllRules}
          onRuleScopeChange={handleRuleScopeChange}
          onEditRule={ruleEditor.beginEdit}
          onMoveRule={moveConditionalFormatRule}
          onDuplicateRule={duplicateConditionalFormatRule}
          onDeleteRule={deleteConditionalFormatRule}
        />
        {ruleForm.formMode ? (
          <form
            className="mt-auto border-t border-gray-200 px-4 py-4"
            onSubmit={(event) => {
              event.preventDefault();
              ruleEditor.submitRule();
            }}
          >
          <div className="mb-3 flex items-center justify-between">
            <h3 className="text-[13px] font-semibold text-gray-800">
              {ruleEditor.formTitle}
            </h3>
            {ruleForm.formMode === "edit" ? (
              <button
                type="button"
                className="rounded-md px-2 py-1 text-[12px] text-gray-600 hover:bg-gray-100"
                onClick={ruleEditor.closeForm}
              >
                {t("conditionalFormat.cancelEdit")}
              </button>
            ) : null}
          </div>
          <ConditionalFormatRuleFormFields
            actions={ruleEditor.formActions}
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
              onClick={ruleEditor.closeForm}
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
