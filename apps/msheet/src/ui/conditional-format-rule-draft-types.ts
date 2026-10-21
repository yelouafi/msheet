import type {
  ConcreteCellFormat as CellFormat,
  ConditionalFormatCondition,
  ConditionalFormatPivotScope,
  SelectionRange,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatRuleFormValues } from "./conditional-format-rule-form-contract";

export type ConditionalFormatRuleDraftValues = Omit<
  ConditionalFormatRuleFormValues,
  "customColors"
>;

export interface ConditionalFormatRuleDraft {
  condition: ConditionalFormatCondition;
  format: Partial<CellFormat>;
  ranges: SelectionRange[];
  scope?: ConditionalFormatPivotScope;
  stopIfTrue: boolean;
}
