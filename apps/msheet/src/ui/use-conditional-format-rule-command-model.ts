import {
  useMemo,
} from "react";
import type {
  CellFormat,
  ConditionalFormatCondition,
  ConditionalFormatPivotScope,
  SelectionRange,
  SpreadsheetConditionalFormatRuleCommand,
  SpreadsheetCustomColorCommand,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function dispatchConditionalFormatRuleCommand(
  command: SpreadsheetConditionalFormatRuleCommand,
): boolean {
  return getSession().conditionalFormats.dispatchRuleCommand(command);
}

function createRememberCustomColorCommand(color: string): SpreadsheetCustomColorCommand {
  return {
    kind: "rememberCustomColor",
    color,
  };
}

function dispatchCustomColorCommand(command: SpreadsheetCustomColorCommand): boolean {
  return getSession().toolbar.dispatchCustomColorCommand(command);
}

function addConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
  scope?: ConditionalFormatPivotScope,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "addConditionalFormatRule",
    condition,
    format,
    ranges,
    stopIfTrue,
    scope,
  });
}

function updateConditionalFormatRule(
  ruleId: string,
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
  scope?: ConditionalFormatPivotScope,
): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "updateConditionalFormatRule",
    ruleId,
    condition,
    format,
    ranges,
    stopIfTrue,
    scope,
  });
}

function duplicateConditionalFormatRule(ruleId: string): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "duplicateConditionalFormatRule",
    ruleId,
  });
}

function deleteConditionalFormatRule(ruleId: string): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "deleteConditionalFormatRule",
    ruleId,
  });
}

function clearSelectedConditionalFormatRules(): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "clearSelectedConditionalFormatRules",
  });
}

function clearAllConditionalFormatRules(): boolean {
  return dispatchConditionalFormatRuleCommand({
    kind: "clearAllConditionalFormatRules",
  });
}

function moveConditionalFormatRule(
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
  updateConditionalFormatRule: typeof updateConditionalFormatRule;
}

export interface ConditionalFormatCustomColorCommands {
  createRememberCustomColorCommand: typeof createRememberCustomColorCommand;
  dispatchCommand: typeof dispatchCustomColorCommand;
}

export interface ConditionalFormatRuleCommandModel {
  actions: ConditionalFormatRuleCommandActions;
  customColorCommands: ConditionalFormatCustomColorCommands;
}

export function useConditionalFormatRuleCommandModel(): ConditionalFormatRuleCommandModel {
  const actions = useMemo<ConditionalFormatRuleCommandActions>(() => ({
    addConditionalFormatRule,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    deleteConditionalFormatRule,
    dispatchCommand: dispatchConditionalFormatRuleCommand,
    duplicateConditionalFormatRule,
    moveConditionalFormatRule,
    updateConditionalFormatRule,
  }), []);
  const customColorCommands = useMemo<ConditionalFormatCustomColorCommands>(() => ({
    createRememberCustomColorCommand,
    dispatchCommand: dispatchCustomColorCommand,
  }), []);

  return {
    actions,
    customColorCommands,
  };
}
