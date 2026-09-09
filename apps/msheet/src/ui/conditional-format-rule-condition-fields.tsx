import { ConditionalDropdown } from "./conditional-format-dropdown";
import { ConditionalFormatNumberConditionFields } from "./conditional-format-number-condition-fields";
import {
  ConditionalFormatReferenceInput,
  type ConditionalFormatReferenceInputBridge,
} from "./conditional-format-reference-input";
import { ConditionalFormatRankedConditionFields } from "./conditional-format-ranked-condition-fields";
import type {
  ConditionalFormatRuleFormActions,
  ConditionalFormatRuleFormDerived,
  ConditionalFormatRuleFormReferenceEditing,
  ConditionalFormatRuleFormRuleOptions,
  ConditionalFormatRuleFormValidation,
  ConditionalFormatRuleFormValues,
} from "./conditional-format-rule-form-contract";
import { ConditionalFormatSingleReferenceConditionField } from "./conditional-format-single-reference-condition-field";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";
import type { SpreadsheetConditionalFormatPivotScopeReadModel } from "./spreadsheet-ui-session";

interface ConditionalFormatRuleConditionFieldsProps {
  actions: ConditionalFormatRuleFormActions;
  derived: ConditionalFormatRuleFormDerived;
  referenceEditing: ConditionalFormatRuleFormReferenceEditing;
  pivotScopeOption: SpreadsheetConditionalFormatPivotScopeReadModel | null;
  ruleOptions: ConditionalFormatRuleFormRuleOptions;
  validation: ConditionalFormatRuleFormValidation;
  values: ConditionalFormatRuleFormValues;
}

export function ConditionalFormatRuleConditionFields({
  actions,
  derived,
  referenceEditing,
  pivotScopeOption,
  ruleOptions,
  validation,
  values,
}: ConditionalFormatRuleConditionFieldsProps) {
  const { t } = useConditionalFormatUiStrings();
  const {
    dateValue,
    formulaValue,
    operator,
    rangeText,
    rankedMode,
    rankedValue,
    textValue,
    threshold,
    threshold2,
  } = values;
  const {
    dateValueErrorVisible,
    formulaValueErrorVisible,
    rangeInvalid,
    textValueErrorVisible,
    threshold2ErrorVisible,
    thresholdErrorVisible,
  } = validation;
  const {
    needsDateValue,
    needsFormulaValue,
    needsNumericValue,
    needsRankedValue,
    needsSecondThreshold,
    needsTextValue,
  } = derived;
  const {
    activeRuleFamilyId,
    ruleFamilyOptions,
    ruleOptionChoices,
  } = ruleOptions;
  const {
    clearReferenceTarget,
    focusReferenceTarget,
    getReferenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
  } = referenceEditing;
  const {
    selectRuleFamily,
    selectRuleOperator,
    setDateValue,
    setFormulaValue,
    setRankedMode,
    setRankedValue,
    setRangeText,
    setPivotScope,
    setTextValue,
    setThreshold,
    setThreshold2,
  } = actions;
  const referenceInputBridge: ConditionalFormatReferenceInputBridge = {
    focusReferenceTarget,
    getReferenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
  };

  return (
    <div className="space-y-3 rounded-md border border-slate-200 bg-slate-50/70 px-3 py-3 shadow-[inset_3px_0_0_rgba(100,116,139,0.28)]">
      {pivotScopeOption ? (
        <label className="block">
          <span className="mb-1 block text-[13px] font-medium text-gray-700">
            {t("conditionalFormat.applyScope")}
          </span>
          <select
            data-testid="conditional-format-apply-scope"
            className="h-[32px] w-full rounded-md border border-gray-300 bg-white px-2 text-[13px] text-gray-800"
            value={values.pivotScope ? "pivotTableValues" : "selection"}
            onFocus={clearReferenceTarget}
            onChange={(event) => {
              setPivotScope(
                event.target.value === "pivotTableValues"
                  ? { ...pivotScopeOption.scope }
                  : null,
              );
            }}
            aria-label={t("conditionalFormat.applyScope")}
          >
            <option value="selection">{t("conditionalFormat.applyScopeSelection")}</option>
            <option value="pivotTableValues">
              {t("conditionalFormat.applyScopePivotValues", {
                measure: pivotScopeOption.measureCaption,
                pivot: pivotScopeOption.pivotTableName,
              })}
            </option>
          </select>
        </label>
      ) : null}
      <ConditionalFormatReferenceInput
        ariaLabel={t("conditionalFormat.applyToRange")}
        baseClassName="h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800"
        bridge={referenceInputBridge}
        errorId="conditional-format-range-error"
        errorMessage={t("conditionalFormat.invalidRange")}
        invalid={rangeInvalid}
        disabled={values.pivotScope !== null}
        label={t("conditionalFormat.applyToRange")}
        target="applyRange"
        value={rangeText}
        onValueChange={setRangeText}
      />
      <div className="block">
        <span className="mb-1 block text-[13px] font-medium text-gray-700">
          {t("conditionalFormat.rule")}
        </span>
        <div
          data-testid="conditional-format-rule-chooser"
          className="space-y-2 rounded-md border border-gray-200 bg-white p-2"
        >
          <ConditionalDropdown
            value={activeRuleFamilyId}
            options={ruleFamilyOptions}
            ariaLabel={t("conditionalFormat.ruleFamily")}
            onChange={(nextValue) => selectRuleFamily(nextValue)}
            buttonTestId="conditional-format-rule-family-select"
            menuTestId="conditional-format-rule-family-menu"
          />
          <ConditionalDropdown
            value={operator}
            options={ruleOptionChoices}
            ariaLabel={t("conditionalFormat.operator")}
            onChange={(nextValue) => selectRuleOperator(nextValue)}
            buttonTestId="conditional-format-rule-option-select"
            menuTestId="conditional-format-rule-option-menu"
          />
          {needsNumericValue ? (
            <ConditionalFormatNumberConditionFields
              bridge={referenceInputBridge}
              invalidMessage={t("conditionalFormat.invalidNumberOperand")}
              needsSecondThreshold={needsSecondThreshold}
              threshold={threshold}
              threshold2={threshold2}
              threshold2ErrorVisible={threshold2ErrorVisible}
              thresholdErrorVisible={thresholdErrorVisible}
              threshold2Label={t("conditionalFormat.threshold2")}
              thresholdLabel={t("conditionalFormat.threshold")}
              setThreshold={setThreshold}
              setThreshold2={setThreshold2}
            />
          ) : null}
          {needsTextValue ? (
            <ConditionalFormatSingleReferenceConditionField
              ariaLabel={t("conditionalFormat.textValue")}
              bridge={referenceInputBridge}
              errorId="conditional-format-text-error"
              errorMessage={t("conditionalFormat.invalidTextOperand")}
              invalid={textValueErrorVisible}
              target="textValue"
              value={textValue}
              onValueChange={setTextValue}
            />
          ) : null}
          {needsDateValue ? (
            <ConditionalFormatSingleReferenceConditionField
              ariaLabel={t("conditionalFormat.dateValue")}
              bridge={referenceInputBridge}
              errorId="conditional-format-date-error"
              errorMessage={t("conditionalFormat.invalidDateOperand")}
              invalid={dateValueErrorVisible}
              target="dateValue"
              value={dateValue}
              onValueChange={setDateValue}
            />
          ) : null}
          {needsFormulaValue ? (
            <ConditionalFormatSingleReferenceConditionField
              ariaLabel={t("conditionalFormat.formulaValue")}
              bridge={referenceInputBridge}
              errorId="conditional-format-formula-error"
              errorMessage={t("conditionalFormat.invalidFormula")}
              invalid={formulaValueErrorVisible}
              monospace
              target="formulaValue"
              value={formulaValue}
              onValueChange={setFormulaValue}
            />
          ) : null}
          {needsRankedValue ? (
            <ConditionalFormatRankedConditionFields
              clearReferenceTarget={clearReferenceTarget}
              rankModeItemsLabel={t("conditionalFormat.rankModeItems")}
              rankModeLabel={t("conditionalFormat.rankMode")}
              rankModePercentLabel={t("conditionalFormat.rankModePercent")}
              rankedMode={rankedMode}
              rankedValue={rankedValue}
              rankedValueLabel={t("conditionalFormat.rankedValue")}
              setRankedMode={setRankedMode}
              setRankedValue={setRankedValue}
            />
          ) : null}
        </div>
      </div>
    </div>
  );
}
