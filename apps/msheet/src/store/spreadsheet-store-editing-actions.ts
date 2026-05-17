import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { interaction, session } from "./spreadsheet-runtime";

type SpreadsheetStoreEditingActions = Pick<
  SpreadsheetStore,
  | "cancelEdit"
  | "focusGrid"
  | "focusEditor"
  | "insertText"
  | "getSelectionLabel"
  | "getSelectionNameBoxLabel"
  | "pointerDownOnCell"
  | "pointerMoveToCell"
  | "pointerUp"
  | "doubleClickCell"
>;

interface SpreadsheetStoreEditingActionDeps {
  hideClipboardOverlay: () => void;
}

export function createSpreadsheetStoreEditingActions({
  hideClipboardOverlay,
}: SpreadsheetStoreEditingActionDeps): SpreadsheetStoreEditingActions {
  return {
    cancelEdit: () => {
      session.cancelEdit();
      hideClipboardOverlay();
    },
    focusGrid: () => interaction.focusGrid(),
    focusEditor: (start, end) => {
      interaction.focusEditor(start, end);
      hideClipboardOverlay();
    },
    insertText: (text) => {
      session.insertText(text);
      hideClipboardOverlay();
    },
    getSelectionLabel: () => session.getSelectionLabel(),
    getSelectionNameBoxLabel: () => session.getSelectionNameBoxLabel(),
    pointerDownOnCell: (coord, shift, additive) => {
      interaction.pointerDownOnCell(coord, shift, additive);
    },
    pointerMoveToCell: (coord) => interaction.pointerMoveToCell(coord),
    pointerUp: () => interaction.pointerUp(),
    doubleClickCell: (coord) => {
      session.doubleClickCell(coord);
      interaction.focusEditor();
      hideClipboardOverlay();
    },
  };
}
