import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreConditionalFormatActions = Pick<
  SpreadsheetStore,
  | "addConditionalFormatRule"
  | "addCellValueConditionalFormatRule"
  | "addGreaterThanConditionalFormatRule"
  | "updateConditionalFormatRule"
  | "updateCellValueConditionalFormatRule"
  | "updateGreaterThanConditionalFormatRule"
  | "duplicateConditionalFormatRule"
  | "deleteConditionalFormatRule"
  | "clearSelectedConditionalFormatRules"
  | "clearAllConditionalFormatRules"
  | "moveConditionalFormatRule"
>;

export function createSpreadsheetStoreConditionalFormatActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreConditionalFormatActions {
  return {
    addConditionalFormatRule: (condition, format, ranges, stopIfTrue) => {
      const added = session.addConditionalFormatRule(condition, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    addCellValueConditionalFormatRule: (condition, format, ranges, stopIfTrue) => {
      const added = session.addCellValueConditionalFormatRule(condition, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    addGreaterThanConditionalFormatRule: (value, format, ranges, stopIfTrue) => {
      const added = session.addGreaterThanConditionalFormatRule(value, format, ranges, stopIfTrue);
      if (added) {
        hideClipboardOverlay();
      }
      return added;
    },
    updateConditionalFormatRule: (ruleId, condition, format, ranges, stopIfTrue) => {
      const updated = session.updateConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    updateCellValueConditionalFormatRule: (ruleId, condition, format, ranges, stopIfTrue) => {
      const updated = session.updateCellValueConditionalFormatRule(ruleId, condition, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    updateGreaterThanConditionalFormatRule: (ruleId, value, format, ranges, stopIfTrue) => {
      const updated = session.updateGreaterThanConditionalFormatRule(ruleId, value, format, ranges, stopIfTrue);
      if (updated) {
        hideClipboardOverlay();
      }
      return updated;
    },
    duplicateConditionalFormatRule: (ruleId) => {
      const duplicated = session.duplicateConditionalFormatRule(ruleId);
      if (duplicated) {
        hideClipboardOverlay();
      }
      return duplicated;
    },
    deleteConditionalFormatRule: (ruleId) => {
      const deleted = session.deleteConditionalFormatRule(ruleId);
      if (deleted) {
        hideClipboardOverlay();
      }
      return deleted;
    },
    clearSelectedConditionalFormatRules: () => {
      const cleared = session.clearSelectedConditionalFormatRules();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    clearAllConditionalFormatRules: () => {
      const cleared = session.clearAllConditionalFormatRules();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
    moveConditionalFormatRule: (ruleId, direction) => {
      const moved = session.moveConditionalFormatRule(ruleId, direction);
      if (moved) {
        hideClipboardOverlay();
      }
      return moved;
    },
  };
}
