import {
  createConditionalFormatRuleCommandModel,
  type ConditionalFormatRuleCommandModel,
} from "../store/conditional-format-rule-command-model";

export type ConditionalFormatRuleCommandStoreBridge = ConditionalFormatRuleCommandModel;

export function useConditionalFormatRuleCommandStoreBridge(): ConditionalFormatRuleCommandStoreBridge {
  return createConditionalFormatRuleCommandModel();
}
