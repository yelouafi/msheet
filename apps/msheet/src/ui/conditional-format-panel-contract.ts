import type {
  ConcreteCellFormat as CellFormat, ConditionalFormatCondition, ConditionalFormatPivotScope, SelectionRange,
  ConditionalFormatPanelReadModel, ConditionalFormatRuleCommand,
  SpreadsheetCustomColorCommand,
} from "./spreadsheet-ui-session";

/** Existing host bindings for shared presentation; commands remain session-owned. */
export interface ConditionalFormatPanelModel {
  readModel: ConditionalFormatPanelReadModel;
}
export interface ConditionalFormatSelectionModel {
  getActiveSheetId: () => string;
  getCurrentSelectionRanges: () => SelectionRange[];
  getCurrentSelectionRangeText: () => string;
  getRulesMenuAvailability: () => {clearAll: boolean; clearSelected: boolean};
  subscribeSelectionRanges: (listener: (nextRanges: SelectionRange[], activeSheetId: string) => void) => () => void;
}
export interface ConditionalFormatRuleCommandActions {
  addConditionalFormatRule: (condition: ConditionalFormatCondition, format: Partial<CellFormat>, ranges?: SelectionRange[], stopIfTrue?: boolean, scope?: ConditionalFormatPivotScope) => boolean;
  updateConditionalFormatRule: (ruleId: string, condition: ConditionalFormatCondition, format: Partial<CellFormat>, ranges?: SelectionRange[], stopIfTrue?: boolean, scope?: ConditionalFormatPivotScope) => boolean;
  clearAllConditionalFormatRules: () => boolean;
  clearSelectedConditionalFormatRules: () => boolean;
  deleteConditionalFormatRule: (ruleId: string) => boolean;
  dispatchCommand: (command: ConditionalFormatRuleCommand) => boolean;
  duplicateConditionalFormatRule: (ruleId: string) => boolean;
  moveConditionalFormatRule: (ruleId: string, direction: "up" | "down") => boolean;
}
export interface ConditionalFormatRuleCommandModel {
  actions: ConditionalFormatRuleCommandActions;
  customColorCommands: {
    createRememberCustomColorCommand: (color: string) => SpreadsheetCustomColorCommand;
    dispatchCommand: (command: SpreadsheetCustomColorCommand) => boolean;
  };
}
