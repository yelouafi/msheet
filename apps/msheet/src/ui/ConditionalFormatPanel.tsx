import { useUiStrings } from "./ui-i18n";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import { ConditionalFormatRulesList } from "./conditional-format-rules-list";
import { useConditionalFormatPanelModel } from "./use-conditional-format-panel-model";
import { useConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import { useConditionalFormatRuleCommandModel } from "./use-conditional-format-rule-command-model";
import { useConditionalFormatRuleEditor } from "./use-conditional-format-rule-editor";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import { useConditionalFormatRuleOptions } from "./use-conditional-format-rule-options";
import { useConditionalFormatRulesPanel } from "./use-conditional-format-rules-panel";
import { useConditionalFormatSessionModel } from "./use-conditional-format-session-model";
import { useConditionalFormatSelectionModel } from "./use-conditional-format-selection-model";
import { InspectorPanelHeader } from "./inspector-primitives";

interface ConditionalFormatPanelProps {
  onClose: () => void;
  onCollapse?: () => void;
}

export function ConditionalFormatPanel({
  onClose,
  onCollapse = () => undefined,
}: ConditionalFormatPanelProps) {
  const { t } = useUiStrings();
  const panelModel = useConditionalFormatPanelModel();
  const conditionalFormatSession = useConditionalFormatSessionModel();
  const ruleCommandModel = useConditionalFormatRuleCommandModel();
  const {
    allRules,
    customColors,
    formatSettings,
    pivotScopeOption,
    rangeSeparator,
  } = panelModel.viewModel;
  const {
    addConditionalFormatRule,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    deleteConditionalFormatRule,
    duplicateConditionalFormatRule,
    moveConditionalFormatRule,
    updateConditionalFormatRule,
  } = ruleCommandModel.actions;
  const selectionStore = useConditionalFormatSelectionModel(rangeSeparator);
  const ruleForm = useConditionalFormatRuleForm({
    allRules,
    conditionalFormatSession,
    getCurrentSelectionRangeText: selectionStore.getCurrentSelectionRangeText,
    pivotScopeOption,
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
    pickingReferenceTarget,
    toggleReferencePicking,
  } = useConditionalFormatReferenceEditing({
    conditionalFormatSession,
    formMode: ruleForm.formMode,
    getActiveSheetId: selectionStore.getActiveSheetId,
    getCurrentSelectionRanges: selectionStore.getCurrentSelectionRanges,
    getReferenceTargetValue: ruleForm.getReferenceTargetValue,
    parsedRanges: ruleForm.parsedRanges,
    rangeSeparator,
    setRangeText: formFields.actions.setRangeText,
    setReferenceTargetValue: ruleForm.setReferenceTargetValue,
    subscribeSelectionRanges: selectionStore.subscribeSelectionRanges,
  });
  const ruleEditor = useConditionalFormatRuleEditor({
    addConditionalFormatRule,
    clearReferenceTarget,
    closeRulesMenu,
    customColorCommands: ruleCommandModel.customColorCommands,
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
    pickingReferenceTarget,
    toggleReferencePicking,
  };

  return (
    <aside
      role="complementary"
      aria-label={t("conditionalFormat.title")}
      className="absolute inset-0 z-30 flex h-full w-full min-w-0 flex-col border-l border-gray-300 bg-white"
    >
      <InspectorPanelHeader
        title={t("conditionalFormat.title")}
        onCollapse={onCollapse}
        onClose={onClose}
      />
      <div className="flex flex-1 flex-col overflow-y-auto bg-gray-50/60 p-3">
        <div className="overflow-hidden rounded-lg border border-gray-200 bg-white">
          <ConditionalFormatRulesList
          allRules={allRules}
          visibleRules={visibleRules}
          selectedRuleId={ruleForm.formMode === "edit" ? ruleForm.editingRuleId : null}
          ruleScope={ruleScope}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuRef={rulesMenuRef}
          formatRuleTarget={(rule) => {
            if (rule.scope) {
              const scopeModel = conditionalFormatSession.getPivotScopeReadModel(rule.scope);
              if (scopeModel) {
                return t("conditionalFormat.pivotScopeRuleLabel", {
                  measure: scopeModel.measureCaption,
                  pivot: scopeModel.pivotTableName,
                });
              }
            }
            return t("conditionalFormat.rangeLabel", {
              range: conditionalFormatSession.formatRanges(rule.ranges, rangeSeparator),
            });
          }}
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
        </div>
        {ruleForm.formMode ? (
          <form
            className="mt-3 rounded-lg border border-gray-200 bg-white p-3"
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
            pivotScopeOption={ruleForm.pivotScopeOption}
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
