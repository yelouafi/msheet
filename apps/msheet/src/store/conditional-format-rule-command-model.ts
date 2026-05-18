import type {
  CellFormat,
  ConditionalFormatCondition,
  SelectionRange,
} from "@msheet/session";
import { rememberCustomColor } from "./custom-color-model";
import { session } from "./spreadsheet-runtime";

function dismissClipboardOverlayIfChanged(changed: boolean): boolean {
  if (changed) {
    session.dismissClipboardOverlay();
  }
  return changed;
}

export function addConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.addConditionalFormatRule(condition, format, ranges, stopIfTrue),
  );
}

export function addCellValueConditionalFormatRule(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.addCellValueConditionalFormatRule(condition, format, ranges, stopIfTrue),
  );
}

export function addGreaterThanConditionalFormatRule(
  value: number,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.addGreaterThanConditionalFormatRule(value, format, ranges, stopIfTrue),
  );
}

export function updateConditionalFormatRule(
  ruleId: string,
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.updateConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue),
  );
}

export function updateCellValueConditionalFormatRule(
  ruleId: string,
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.updateCellValueConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue),
  );
}

export function updateGreaterThanConditionalFormatRule(
  ruleId: string,
  value: number,
  format: Partial<CellFormat>,
  ranges?: SelectionRange[],
  stopIfTrue?: boolean,
): boolean {
  return dismissClipboardOverlayIfChanged(
    session.updateGreaterThanConditionalFormatRule(ruleId, value, format, ranges, stopIfTrue),
  );
}

export function duplicateConditionalFormatRule(ruleId: string): boolean {
  return dismissClipboardOverlayIfChanged(session.duplicateConditionalFormatRule(ruleId));
}

export function deleteConditionalFormatRule(ruleId: string): boolean {
  return dismissClipboardOverlayIfChanged(session.deleteConditionalFormatRule(ruleId));
}

export function clearSelectedConditionalFormatRules(): boolean {
  return dismissClipboardOverlayIfChanged(session.clearSelectedConditionalFormatRules());
}

export function clearAllConditionalFormatRules(): boolean {
  return dismissClipboardOverlayIfChanged(session.clearAllConditionalFormatRules());
}

export function moveConditionalFormatRule(
  ruleId: string,
  direction: "up" | "down",
): boolean {
  return dismissClipboardOverlayIfChanged(session.moveConditionalFormatRule(ruleId, direction));
}

export interface ConditionalFormatRuleCommandActions {
  addConditionalFormatRule: typeof addConditionalFormatRule;
  clearAllConditionalFormatRules: typeof clearAllConditionalFormatRules;
  clearSelectedConditionalFormatRules: typeof clearSelectedConditionalFormatRules;
  deleteConditionalFormatRule: typeof deleteConditionalFormatRule;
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
