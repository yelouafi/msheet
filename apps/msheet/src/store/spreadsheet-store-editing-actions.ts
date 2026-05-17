import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { interaction, session } from "./spreadsheet-runtime";

type SpreadsheetStoreEditingActions = Pick<
  SpreadsheetStore,
  | "startEditing"
  | "setEditValue"
  | "setEditCursorPos"
  | "setEditorSelection"
  | "commitEdit"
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
  get: () => SpreadsheetStore;
  hideClipboardOverlay: () => void;
}

export function createSpreadsheetStoreEditingActions({
  get,
  hideClipboardOverlay,
}: SpreadsheetStoreEditingActionDeps): SpreadsheetStoreEditingActions {
  return {
    startEditing: (initialValue?) => {
      session.startEditing(initialValue);
      interaction.focusEditor();
      hideClipboardOverlay();
    },
    setEditValue: (value) => {
      session.setEditValue(value);
      hideClipboardOverlay();
    },
    setEditCursorPos: (pos) => {
      const state = get();
      if (state.editorSelectionStart === pos && state.editorSelectionEnd === pos) {
        return;
      }
      session.setEditorSelection(pos, pos);
      hideClipboardOverlay();
    },
    setEditorSelection: (start, end, preserveFormulaAutocomplete = false) => {
      const nextEnd = end ?? start;
      const state = get();
      if (state.editorSelectionStart === start && state.editorSelectionEnd === nextEnd) {
        return;
      }
      session.setEditorSelection(start, nextEnd, preserveFormulaAutocomplete);
      hideClipboardOverlay();
    },
    commitEdit: () => {
      session.commitEdit();
      hideClipboardOverlay();
    },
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
