import type { ConcreteCellFormat as CellFormat, SelectionRange } from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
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
  formulaInput: ConditionalFormatFormulaInputService;
  parsedRanges: SelectionRange[] | null;
  values: ConditionalFormatRuleDraftValues;
}

export function buildConditionalFormatRuleDraft({
  canApply,
  editingRegularFormat,
  formulaInput,
  parsedRanges,
  values,
}: BuildConditionalFormatRuleDraftArgs): ConditionalFormatRuleDraft | null {
  if (!canApply || (!parsedRanges && !values.pivotScope)) return null;
  const condition = buildConditionalFormatRuleCondition(values, formulaInput);
  if (!condition) return null;
  const format: Partial<CellFormat> = condition.type === "colorScale"
    ? { bgColor: values.minColor }
    : condition.type === "dataBar" || condition.type === "iconSet"
      ? {}
      : buildConditionalFormatRegularRuleFormat(values, editingRegularFormat);

  return {
    condition,
    format,
    ranges: parsedRanges ?? [],
    ...(values.pivotScope ? { scope: { ...values.pivotScope } } : {}),
    stopIfTrue: values.stopIfTrue,
  };
}
