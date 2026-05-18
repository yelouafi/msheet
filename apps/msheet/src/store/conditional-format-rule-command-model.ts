import type {
  CellFormat,
  ConditionalFormatCondition,
  SelectionRange,
  SpreadsheetConditionalFormatRuleCommand,
} from "@msheet/session";
import { rememberCustomColor } from "./custom-color-model";
import { session } from "./spreadsheet-runtime";

export function dispatchConditionalFormatRuleCommand(
  command: SpreadsheetConditionalFormatRuleCommand,
): boolean {
  return session.dispatchConditionalFormatRuleCommand(command);
}

export function addConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "addConditionalFormatRule",
    condition,
    format,
    ranges,
    stopIfTrue,
  });
}

export function addCellValueConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "addCellValueConditionalFormatRule",
    condition,
    format,
    ranges,
    stopIfTrue,
  });
}

export function addGreaterThanConditionalFormatRule(
  value: number,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "addGreaterThanConditionalFormatRule",
    value,
    format,
    ranges,
    stopIfTrue,
  });
}

export function updateConditionalFormatRule(
  ruleId: string,
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "updateConditionalFormatRule",
    ruleId,
    condition,
    format,
    ranges,
    stopIfTrue,
  });
}

export function updateCellValueConditionalFormatRule(
  ruleId: string,
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "updateCellValueConditionalFormatRule",
    ruleId,
    condition,
    format,
    ranges,
    stopIfTrue,
  });
}

export function updateGreaterThanConditionalFormatRule(
  ruleId: string,
  value: number,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "updateGreaterThanConditionalFormatRule",
    ruleId,
    value,
    format,
    ranges,
    stopIfTrue,
  });
}

export function duplicateConditionalFormatRule(ruleId: string): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "duplicateConditionalFormatRule",
    ruleId,
  });
}

export function deleteConditionalFormatRule(ruleId: string): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "deleteConditionalFormatRule",
    ruleId,
  });
}

export function clearSelectedConditionalFormatRules(): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "clearSelectedConditionalFormatRules",
  });
}

export function clearAllConditionalFormatRules(): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "clearAllConditionalFormatRules",
  });
}

export function moveConditionalFormatRule(
  ruleId: string,
  direction: "up" | "down",
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "moveConditionalFormatRule",
    ruleId,
    direction,
  });
}

export interface ConditionalFormatRuleCommandActions {
  addConditionalFormatRule: typeof addConditionalFormatRule;
  clearAllConditionalFormatRules: typeof clearAllConditionalFormatRules;
  clearSelectedConditionalFormatRules: typeof clearSelectedConditionalFormatRules;
  deleteConditionalFormatRule: typeof deleteConditionalFormatRule;
  dispatchCommand: typeof dispatchConditionalFormatRuleCommand;
  duplicateConditionalFormatRule: typeof duplicateConditionalFormatRule;
  moveConditionalFormatRule: typeof moveConditionalFormatRule;
  rememberCustomColor: typeof rememberCustomColor;
  updateConditionalFormatRule: typeof updateConditionalFormatRule;
}

export interface ConditionalFormatRuleCommandModel {
  actions: ConditionalFormatRuleCommandActions;
}

export const conditionalFormatRuleCommandActions: ConditionalFormatRuleCommandActions = {
  addConditionalFormatRule,
  clearAllConditionalFormatRules,
  clearSelectedConditionalFormatRules,
  deleteConditionalFormatRule,
  dispatchCommand: dispatchConditionalFormatRuleCommand,
  duplicateConditionalFormatRule,
  moveConditionalFormatRule,
  rememberCustomColor,
  updateConditionalFormatRule,
};

export function createConditionalFormatRuleCommandModel(): ConditionalFormatRuleCommandModel {
  return {
    actions: conditionalFormatRuleCommandActions,
  };
}
