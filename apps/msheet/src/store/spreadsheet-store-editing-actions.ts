import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreEditingActions = Pick<
  SpreadsheetStore,
  "getSelectionNameBoxLabel"
>;

export function createSpreadsheetStoreEditingActions(): SpreadsheetStoreEditingActions {
  return {
    getSelectionNameBoxLabel: () => session.getSelectionNameBoxLabel(),
  };
}
