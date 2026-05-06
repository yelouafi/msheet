import type { FocusEvent } from "react";
import { ConditionalDropdown } from "./conditional-format-dropdown";
import { ConditionalFormatNumberConditionFields } from "./conditional-format-number-condition-fields";
import {
  type ConditionalFormatConditionOption,
  type ConditionalFormatReferenceTarget,
  type RulePickerGroupId,
} from "./conditional-format-panel-model";
import {
  ConditionalFormatReferenceInput,
  type ConditionalFormatReferenceInputBridge,
} from "./conditional-format-reference-input";
import { ConditionalFormatRankedConditionFields } from "./conditional-format-ranked-condition-fields";
import { ConditionalFormatSingleReferenceConditionField } from "./conditional-format-single-reference-condition-field";
import { useUiStrings } from "./ui-i18n";

type ReferenceInputTarget = ConditionalFormatReferenceTarget;

interface ConditionalFormatRuleConditionFieldsProps {
  activeRuleFamilyId: RulePickerGroupId;
  dateValue: string;
  dateValueErrorVisible: boolean;
  formulaValue: string;
  formulaValueErrorVisible: boolean;
  needsDateValue: boolean;
  needsFormulaValue: boolean;
  needsNumericValue: boolean;
  needsRankedValue: boolean;
  needsSecondThreshold: boolean;
  needsTextValue: boolean;
  operator: ConditionalFormatConditionOption;
  rangeInvalid: boolean;
  rangeText: string;
  rankedMode: "count" | "percent";
  rankedValue: string;
  ruleFamilyOptions: Array<{ value: RulePickerGroupId; label: string }>;
  ruleOptionChoices: Array<{ value: ConditionalFormatConditionOption; label: string }>;
  textValue: string;
  textValueErrorVisible: boolean;
  threshold: string;
  threshold2: string;
  threshold2ErrorVisible: boolean;
  thresholdErrorVisible: boolean;
  clearReferenceTarget: () => void;
  focusReferenceTarget: (
    target: ReferenceInputTarget,
    event: FocusEvent<HTMLInputElement>,
  ) => void;
  getReferenceInputClass: (
    target: ReferenceInputTarget,
    baseClassName: string,
    options?: { invalid?: boolean },
  ) => string;
  handleReferenceInputActivity: (
    target: ReferenceInputTarget,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  handleReferenceInputChange: (
    target: ReferenceInputTarget,
    setter: (value: string) => void,
  ) => (event: { currentTarget: HTMLInputElement }) => void;
  registerReferenceInput: (
    target: ReferenceInputTarget,
  ) => (node: HTMLInputElement | null) => void;
  selectRuleFamily: (groupId: RulePickerGroupId) => void;
  selectRuleOperator: (operator: ConditionalFormatConditionOption) => void;
  setDateValue: (value: string) => void;
  setFormulaValue: (value: string) => void;
  setRankedMode: (value: "count" | "percent") => void;
  setRankedValue: (value: string) => void;
  setRangeText: (value: string) => void;
  setTextValue: (value: string) => void;
  setThreshold: (value: string) => void;
  setThreshold2: (value: string) => void;
}

export function ConditionalFormatRuleConditionFields({
  activeRuleFamilyId,
  dateValue,
  dateValueErrorVisible,
  formulaValue,
  formulaValueErrorVisible,
  needsDateValue,
  needsFormulaValue,
  needsNumericValue,
  needsRankedValue,
  needsSecondThreshold,
  needsTextValue,
  operator,
  rangeInvalid,
  rangeText,
  rankedMode,
  rankedValue,
  ruleFamilyOptions,
  ruleOptionChoices,
  textValue,
  textValueErrorVisible,
  threshold,
  threshold2,
  threshold2ErrorVisible,
  thresholdErrorVisible,
  clearReferenceTarget,
  focusReferenceTarget,
  getReferenceInputClass,
  handleReferenceInputActivity,
  handleReferenceInputChange,
  registerReferenceInput,
  selectRuleFamily,
  selectRuleOperator,
  setDateValue,
  setFormulaValue,
  setRankedMode,
  setRankedValue,
  setRangeText,
  setTextValue,
  setThreshold,
  setThreshold2,
}: ConditionalFormatRuleConditionFieldsProps) {
  const { t } = useUiStrings();
  const referenceInputBridge: ConditionalFormatReferenceInputBridge = {
    focusReferenceTarget,
    getReferenceInputClass,
    handleReferenceInputActivity,
    handleReferenceInputChange,
    registerReferenceInput,
  };

  return (
    <div className="space-y-3 rounded-md border border-slate-200 bg-slate-50/70 px-3 py-3 shadow-[inset_3px_0_0_rgba(100,116,139,0.28)]">
      <ConditionalFormatReferenceInput
        ariaLabel={t("conditionalFormat.applyToRange")}
        baseClassName="h-[32px] w-full rounded-md border px-2 text-[13px] text-gray-800"
        bridge={referenceInputBridge}
        errorId="conditional-format-range-error"
        errorMessage={t("conditionalFormat.invalidRange")}
        invalid={rangeInvalid}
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
