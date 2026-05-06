import type { ConditionalFormatRule } from "./spreadsheet-ui-session";
import { formatConditionalFormatRanges } from "../store/conditional-format-helpers";

export const EMPTY_RULES: ConditionalFormatRule[] = [];

export function formatRuleRanges(
  rule: ConditionalFormatRule,
  separator: string,
): string {
  return formatConditionalFormatRanges(rule.ranges, separator);
}
