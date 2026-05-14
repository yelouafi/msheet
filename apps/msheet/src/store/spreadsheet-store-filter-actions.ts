import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreFilterActions = Pick<
  SpreadsheetStore,
  | "canCreateRangeFilter"
  | "createRangeFilterFromSelection"
  | "canFilterBySelectedCellValue"
  | "filterBySelectedCellValue"
  | "dispatchFilterHeaderMenuCommand"
  | "canClearRangeFilters"
  | "clearRangeFilters"
>;

export function createSpreadsheetStoreFilterActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreFilterActions {
  return {
    canCreateRangeFilter: () => session.canCreateRangeFilter(),
    createRangeFilterFromSelection: () => {
      const created = session.createRangeFilterFromSelection();
      if (created) {
        hideClipboardOverlay();
      }
      return created;
    },
    canFilterBySelectedCellValue: () => session.canFilterBySelectedCellValue(),
    filterBySelectedCellValue: () => {
      const filtered = session.filterBySelectedCellValue();
      if (filtered) {
        hideClipboardOverlay();
      }
      return filtered;
    },
    dispatchFilterHeaderMenuCommand: (command) => {
      const handled = session.executeFilterHeaderMenuCommand(command);
      if (handled) {
        hideClipboardOverlay();
      }
      return handled;
    },
    canClearRangeFilters: () => session.canClearRangeFilters(),
    clearRangeFilters: () => {
      const cleared = session.clearRangeFilters();
      if (cleared) {
        hideClipboardOverlay();
      }
      return cleared;
    },
  };
}
