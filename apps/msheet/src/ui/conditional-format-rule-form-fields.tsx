import { ConditionalFormatRuleConditionFields } from "./conditional-format-rule-condition-fields";
import { ConditionalFormatRuleOutputFields } from "./conditional-format-rule-output-fields";
import type {
  ConditionalFormatRuleFormActions,
  ConditionalFormatRuleFormDerived,
  ConditionalFormatRuleFormFormatSettings,
  ConditionalFormatRuleFormReferenceEditing,
  ConditionalFormatRuleFormRuleOptions,
  ConditionalFormatRuleFormValidation,
  ConditionalFormatRuleFormValues,
} from "./conditional-format-rule-form-contract";
import type { SpreadsheetConditionalFormatPivotScopeReadModel } from "./spreadsheet-ui-session";
import { useConditionalFormatUiStrings } from "./conditional-format-ui-language";

interface ConditionalFormatRuleFormFieldsProps {
  actions: ConditionalFormatRuleFormActions;
  derived: ConditionalFormatRuleFormDerived;
  formatSettings: ConditionalFormatRuleFormFormatSettings;
  referenceEditing: ConditionalFormatRuleFormReferenceEditing;
  pivotScopeOption: SpreadsheetConditionalFormatPivotScopeReadModel | null;
  ruleOptions: ConditionalFormatRuleFormRuleOptions;
  validation: ConditionalFormatRuleFormValidation;
  values: ConditionalFormatRuleFormValues;
}

export function ConditionalFormatRuleFormFields({
  actions,
  derived,
  formatSettings,
  referenceEditing,
  pivotScopeOption,
  ruleOptions,
  validation,
  values,
}: ConditionalFormatRuleFormFieldsProps) {
  const { t } = useConditionalFormatUiStrings();

  return (
    <div className="space-y-3">
      <ConditionalFormatRuleConditionFields
        actions={actions}
        derived={derived}
        referenceEditing={referenceEditing}
        pivotScopeOption={pivotScopeOption}
        ruleOptions={ruleOptions}
        validation={validation}
        values={values}
      />
      <ConditionalFormatRuleOutputFields
        actions={actions}
        derived={derived}
        formatSettings={formatSettings}
        referenceEditing={referenceEditing}
        validation={validation}
        values={values}
      />
      <label className="flex items-center gap-2 text-[13px] font-medium text-gray-700">
        <input
          type="checkbox"
          className="h-4 w-4 rounded border-gray-300 text-blue-600"
          checked={values.stopIfTrue}
          onFocus={referenceEditing.clearReferenceTarget}
          onChange={(event) => actions.setStopIfTrue(event.target.checked)}
          aria-label={t("conditionalFormat.stopIfTrue")}
        />
        <span>{t("conditionalFormat.stopIfTrue")}</span>
      </label>
    </div>
  );
}
