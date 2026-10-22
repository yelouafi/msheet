import {useEffect, useRef, useState} from "react";
import {UiLanguageProvider} from "./kit/ui-language";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";
import type {ConditionalFormatSessionBridge} from "./conditional-format-session-bridge";
import { ConditionalFormatRuleFormFields } from "./conditional-format-rule-form-fields";
import { ConditionalFormatRulesList } from "./conditional-format-rules-list";
import type { ConditionalFormatPanelModel } from "./conditional-format-panel-contract";
import { useConditionalFormatReferenceEditing } from "./use-conditional-format-reference-editing";
import type { ConditionalFormatRuleCommandModel, ConditionalFormatRuleCommandActions } from "./conditional-format-panel-contract";
import { useConditionalFormatRuleEditor } from "./use-conditional-format-rule-editor";
import { useConditionalFormatRuleForm } from "./use-conditional-format-rule-form";
import { useConditionalFormatRuleOptions } from "./use-conditional-format-rule-options";
import { useConditionalFormatRulesPanel } from "./use-conditional-format-rules-panel";
import type { ReferencePicker } from "./controls/use-reference-pick-field";
import type { ConditionalFormatSelectionModel } from "./conditional-format-panel-contract";
import {Button} from "./kit/Button";
import {InlineError} from "./kit/InlineError";
import {PanelSection, PanelShell} from "./kit/PanelShell";
import {useCommitFieldRegistration, useCommitFieldScope} from "./kit/use-commit-field";

export interface ConditionalFormatPanelProps {
  onClose: () => void;
  onCollapse?: () => void;
}

type PanelCommands = {[K in keyof ConditionalFormatRuleCommandActions]: (...args: Parameters<ConditionalFormatRuleCommandActions[K]>) => boolean | Promise<boolean>};
export interface ConditionalFormatPanelContentProps extends ConditionalFormatPanelProps {
  displayLanguage?: DisplayLanguageSetting;
  panelModel: ConditionalFormatPanelModel;
  conditionalFormatSession: ConditionalFormatSessionBridge;
  ruleCommandModel: {actions: PanelCommands; customColorCommands: ConditionalFormatRuleCommandModel["customColorCommands"]};
  selectionStore: ConditionalFormatSelectionModel;
  /** The session's reference pick, for the rule form's reference fields. */
  picker: ReferencePicker;
  /** The worksheet whose rules the panel edits (its captured target). */
  owner: {sheetId: string; sheetName: string};
  enabled?: boolean; pending?: boolean; error?: string;
}

/**
 * The conditional formatting panel (docs/ui-shell.md, Draft + Save): the rules of its worksheet, and a rule form whose
 * draft only Save dispatches. The open form's draft belongs to the panel's commit-field scope, so a rail switch or close
 * waits while it holds changes (Save, or Revert to discard them); it never commits on a switch.
 */
export function ConditionalFormatPanelContent({
  displayLanguage, panelModel, conditionalFormatSession, ruleCommandModel, selectionStore, picker, owner,
  enabled = true, pending = false, error,
  onClose,
  onCollapse = () => undefined,
}: ConditionalFormatPanelContentProps) {
  const {t} = getUiStrings(displayLanguage);
  const {
    allRules,
    customColors,
    formatSettings,
    pivotScopeOption,
    rangeSeparator,
  } = panelModel.readModel;
  const {
    addConditionalFormatRule,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    deleteConditionalFormatRule,
    duplicateConditionalFormatRule,
    moveConditionalFormatRule,
    updateConditionalFormatRule,
  } = ruleCommandModel.actions;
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
    displayLanguage,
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
    ruleScopeSelectionRanges,
    rulesMenuAvailability,
    rulesMenuOpen,
    rulesMenuAnchorRef,
    toggleRulesMenu,
    visibleRules,
    confirmingClearAll,
    cancelClearAll,
    confirmClearAll,
  } = useConditionalFormatRulesPanel({
    allRules,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    onClearAllRulesCleared: closeForm,
    rulesIntersectRanges: conditionalFormatSession.rulesIntersectRanges,
    selectionStore,
    ownerSheetId: owner.sheetId,
    frozen: ruleForm.formMode !== null,
  });
  const referenceEditing = useConditionalFormatReferenceEditing({
    conditionalFormatSession,
    picker,
    ownerSheetId: owner.sheetId,
    formMode: ruleForm.formMode,
    getReferenceTargetValue: ruleForm.getReferenceTargetValue,
    parsedRanges: ruleForm.parsedRanges,
    setReferenceTargetValue: ruleForm.setReferenceTargetValue,
  });
  const ruleEditor = useConditionalFormatRuleEditor({
    displayLanguage,
    addConditionalFormatRule,
    clearReferenceTarget: referenceEditing.clearReferenceTarget,
    cancelReferencePick: referenceEditing.cancelActivePick,
    closeRulesMenu,
    customColorCommands: ruleCommandModel.customColorCommands,
    resolveRuleFamilyOperator,
    ruleForm,
    updateConditionalFormatRule,
  });
  // The rule form's draft, as the panel's scope sees it: only Save commits it, so a pending switch stays blocked until
  // the draft is saved or reverted (Revert closes the form).
  const formRef = useRef<HTMLFormElement>(null);
  useCommitFieldRegistration({
    element: () => formRef.current,
    isDirty: () => ruleForm.dirty,
    commit: () => Promise.resolve(!ruleForm.dirty),
    revert: () => ruleEditor.closeForm(),
  }, ruleForm.dirty);
  // Opening another rule or a new one replaces the form: while it holds a draft, that waits like a rail switch (Save or
  // revert first) instead of discarding it.
  const scope = useCommitFieldScope();
  const unlessDirty = <A extends unknown[]>(action: (...args: A) => void) => (...args: A) => {
    if (ruleForm.dirty) {scope?.setBlocked(true); return;}
    action(...args);
  };

  const formValues = {
    ...formFields.values,
    customColors,
  };
  // Save while a field picks from the grid saves what the field shows: the pick commits into its draft first, and the
  // rule is submitted once that draft has rendered. A refused pick (a cross-sheet Applies to) keeps picking instead.
  const [submitAfterPick, setSubmitAfterPick] = useState(false);
  const submit = () => {
    const pick = referenceEditing.commitActivePick();
    if (pick === "committed") setSubmitAfterPick(true);
    else if (pick === "none") ruleEditor.submitRule();
  };
  useEffect(() => {
    if (!submitAfterPick) return;
    setSubmitAfterPick(false);
    ruleEditor.submitRule();
  }, [submitAfterPick, ruleEditor]);
  const title = t("conditionalFormat.title");
  const target = ruleScope === "selection"
    ? t("conditionalFormat.targetSelection", {range: conditionalFormatSession.formatRanges(ruleScopeSelectionRanges, rangeSeparator), sheet: owner.sheetName})
    : t("conditionalFormat.targetWorksheet", {sheet: owner.sheetName});
  const alerts = error || ruleForm.lostDraft ? <div className="flex flex-col gap-1 px-3 py-2">
    {error ? <InlineError>{error}</InlineError> : null}
    {ruleForm.lostDraft ? <p role="status" className="text-caption text-fg-secondary">{t("inspector.draftDiscarded")}</p> : null}
  </div> : null;

  return (
    <UiLanguageProvider displayLanguage={displayLanguage}>
    <PanelShell label={title} title={title} target={target} blockedMessage={t("inspector.draftBlockedSave")} busy={pending} alerts={alerts} onClose={onClose} onCollapse={onCollapse}>
      <fieldset disabled={!enabled || pending} className="flex min-h-0 flex-1 flex-col gap-4 overflow-y-auto p-3">
        <ConditionalFormatRulesList
          allRules={allRules}
          visibleRules={visibleRules}
          selectedRuleId={ruleForm.formMode === "edit" ? ruleForm.editingRuleId : null}
          ruleScope={ruleScope}
          rulesMenuOpen={rulesMenuOpen}
          rulesMenuAvailability={rulesMenuAvailability}
          rulesMenuAnchorRef={rulesMenuAnchorRef}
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
          onNewRule={unlessDirty(ruleEditor.openNewForm)}
          onToggleRulesMenu={toggleRulesMenu}
          onCloseRulesMenu={closeRulesMenu}
          onClearSelectedRules={handleClearSelectedRules}
          onClearAllRules={handleClearAllRules}
          confirmingClearAll={confirmingClearAll}
          onConfirmClearAll={confirmClearAll}
          onCancelClearAll={cancelClearAll}
          onRuleScopeChange={handleRuleScopeChange}
          onEditRule={unlessDirty(ruleEditor.beginEdit)}
          onMoveRule={moveConditionalFormatRule}
          onDuplicateRule={duplicateConditionalFormatRule}
          onDeleteRule={deleteConditionalFormatRule}
        />
        {ruleForm.formMode ? (
          <form
            ref={formRef}
            data-testid="conditional-format-rule-form"
            className="flex flex-col gap-3 rounded-control border border-border p-3"
            onKeyDown={(event) => {
              // Escape reverts the draft (closing the form), which also lets a waiting switch proceed.
              if (event.key !== "Escape" || event.defaultPrevented || !ruleForm.dirty) return;
              event.preventDefault(); event.stopPropagation();
              ruleEditor.closeForm();
            }}
            onSubmit={(event) => {
              event.preventDefault();
              submit();
            }}
          >
            <PanelSection title={ruleEditor.formTitle}>
              <fieldset disabled={ruleEditor.pending}>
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
              </fieldset>
            </PanelSection>
            {ruleEditor.submitFailed ? <InlineError>{t("conditionalFormat.applyFailed")}</InlineError> : null}
            <div className="flex justify-end gap-2">
              <Button variant="ghost" onClick={ruleEditor.closeForm}>
                {ruleForm.formMode === "edit" ? t("conditionalFormat.cancelEdit") : t("conditionalFormat.cancel")}
              </Button>
              <Button type="submit" variant="primary" disabled={ruleEditor.pending || !ruleForm.canApply && !referenceEditing.picking}>
                {ruleForm.formMode === "edit" ? t("conditionalFormat.saveRule") : t("conditionalFormat.addRule")}
              </Button>
            </div>
          </form>
        ) : null}
      </fieldset>
    </PanelShell>
    </UiLanguageProvider>
  );
}
