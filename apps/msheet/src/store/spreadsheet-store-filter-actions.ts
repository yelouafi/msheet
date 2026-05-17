import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreFilterActions = Pick<
  SpreadsheetStore,
  | "canFilterBySelectedCellValue"
  | "filterBySelectedCellValue"
  | "dispatchFilterHeaderMenuCommand"
>;

export function createSpreadsheetStoreFilterActions(
  hideClipboardOverlay: () => void,
): SpreadsheetStoreFilterActions {
  return {
    canFilterBySelectedCellValue: () => session.canFilterBySelectedCellValue(),
    filterBySelectedCellValue: () => {
      const filtered = session.filterBySelectedCellValue();
      if (filtered) {
        hideClipboardOverlay();
      }
      return filtered;
    },
    dispatchFilterHeaderMenuCommand: (command) =>
      session.dispatchFilterHeaderMenuCommand(command),
  };
}
