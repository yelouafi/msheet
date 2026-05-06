import type { CellFormat, SelectionRange } from "./spreadsheet-ui-session";
import { buildConditionalFormatRuleCondition } from "./conditional-format-rule-condition-draft";
import { buildConditionalFormatRegularRuleFormat } from "./conditional-format-rule-format-draft";
import type {
  ConditionalFormatRuleDraft,
  ConditionalFormatRuleDraftValues,
} from "./conditional-format-rule-draft-types";

export type {
  ConditionalFormatRuleDraft,
  ConditionalFormatRuleDraftValues,
} from "./conditional-format-rule-draft-types";

interface BuildConditionalFormatRuleDraftArgs {
  canApply: boolean;
  editingRegularFormat: Partial<CellFormat> | undefined;
  parsedRanges: SelectionRange[] | null;
  values: ConditionalFormatRuleDraftValues;
}

export function buildConditionalFormatRuleDraft({
  canApply,
  editingRegularFormat,
  parsedRanges,
  values,
}: BuildConditionalFormatRuleDraftArgs): ConditionalFormatRuleDraft | null {
  if (!canApply || !parsedRanges) return null;
  const condition = buildConditionalFormatRuleCondition(values);
  if (!condition) return null;
  const format: Partial<CellFormat> = condition.type === "colorScale"
    ? { bgColor: values.minColor }
    : condition.type === "dataBar"
      ? {}
      : buildConditionalFormatRegularRuleFormat(values, editingRegularFormat);

  return {
    condition,
    format,
    ranges: parsedRanges,
    stopIfTrue: values.stopIfTrue,
  };
}
