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
import type { ConditionalFormatPivotScopeReadModel } from "./spreadsheet-ui-session";
import {Checkbox} from "./kit/Checkbox";
import {useUiStrings} from "./kit/ui-language";

interface ConditionalFormatRuleFormFieldsProps {
  actions: ConditionalFormatRuleFormActions;
  derived: ConditionalFormatRuleFormDerived;
  formatSettings: ConditionalFormatRuleFormFormatSettings;
  referenceEditing: ConditionalFormatRuleFormReferenceEditing;
  pivotScopeOption: ConditionalFormatPivotScopeReadModel | null;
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
  const { t } = useUiStrings();

  return (
    <div className="flex flex-col gap-3">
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
      <Checkbox
        label={t("conditionalFormat.stopIfTrue")}
        checked={values.stopIfTrue}
        onFocus={referenceEditing.clearReferenceTarget}
        onChange={(event) => actions.setStopIfTrue(event.target.checked)}
      />
    </div>
  );
}
