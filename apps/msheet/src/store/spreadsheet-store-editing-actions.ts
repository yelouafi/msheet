import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { interaction, session, type KeyInput } from "./spreadsheet-runtime";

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
  | "getFormulaArgumentSeparator"
  | "getFormulaBarDisplayValue"
  | "setFormulaAutocompleteIndex"
  | "setFormulaSignatureOptionIndex"
  | "applyFormulaAutocomplete"
  | "applyFormulaSignatureOption"
  | "dismissFormulaAutocomplete"
  | "handleFormulaAutocompleteKey"
  | "handleGridKey"
  | "handleEditorKey"
  | "pointerDownOnCell"
  | "pointerMoveToCell"
  | "pointerUp"
  | "doubleClickCell"
  | "isFormulaMode"
  | "isAtRefInsertPoint"
  | "insertFormulaRef"
  | "extendFormulaRef"
  | "moveFormulaRef"
  | "finishFormulaRef"
>;

interface SpreadsheetStoreEditingActionDeps {
  get: () => SpreadsheetStore;
  hideClipboardOverlay: () => void;
}

function shouldPreserveClipboardOverlayForGridKey(input: KeyInput): boolean {
  const { key, shift = false, meta = false, ctrl = false, alt = false } = input;
  if (alt) return false;
  if (key === "ArrowUp" || key === "ArrowDown" || key === "ArrowLeft" || key === "ArrowRight") {
    return true;
  }
  if (key === "Tab") return true;
  if (key === "Enter" && shift && !meta && !ctrl) return true;
  return false;
}

export function createSpreadsheetStoreEditingActions({
  get,
  hideClipboardOverlay,
}: SpreadsheetStoreEditingActionDeps): SpreadsheetStoreEditingActions {
  const getFormulaAutocompleteResult = () => {
    if (!get().formulaReady || session.getFormulaAssistState().autocompleteIndex < 0) return null;
    return session.getFormulaAutocompleteResult();
  };

  const getFormulaSignatureOptionState = () => {
    if (!get().formulaReady) return null;
    return session.getFormulaSignatureOptionState(
      session.getFormulaAssistState().signatureOptionIndex,
    );
  };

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
    getFormulaArgumentSeparator: () => session.getFormulaArgumentSeparator(),
    getFormulaBarDisplayValue: () => session.getFormulaBarDisplayValue(),
    setFormulaAutocompleteIndex: (index) => {
      session.setFormulaAutocompleteIndex(index);
    },
    setFormulaSignatureOptionIndex: (index) => {
      session.setFormulaSignatureOptionIndex(index);
    },
    applyFormulaAutocomplete: (index) => {
      const applied = session.applyFormulaAutocomplete(index);
      if (!applied) return false;
      hideClipboardOverlay();
      return true;
    },
    applyFormulaSignatureOption: (value) => {
      if (!get().formulaReady) return false;
      const applied = session.applyFormulaSignatureOption(value);
      if (!applied) return false;
      hideClipboardOverlay();
      return true;
    },
    dismissFormulaAutocomplete: () => {
      session.dismissFormulaAutocomplete();
    },
    handleFormulaAutocompleteKey: (input) => {
      const result = getFormulaAutocompleteResult();
      if (result && result.suggestions.length > 0) {
        const { autocompleteIndex } = session.getFormulaAssistState();
        switch (input.key) {
          case "ArrowDown":
            session.setFormulaAutocompleteIndex(
              (autocompleteIndex + 1) % result.suggestions.length,
            );
            return true;
          case "ArrowUp":
            session.setFormulaAutocompleteIndex(
              (autocompleteIndex + result.suggestions.length - 1) % result.suggestions.length,
            );
            return true;
          case "Enter":
          case "Tab":
            return get().applyFormulaAutocomplete();
          case "Escape":
            get().dismissFormulaAutocomplete();
            return true;
          default:
            return false;
        }
      }

      const optionState = getFormulaSignatureOptionState();
      if (!optionState) return false;

      switch (input.key) {
        case "ArrowDown":
          get().setFormulaSignatureOptionIndex(
            (optionState.activeIndex + 1) % optionState.options.length,
          );
          return true;
        case "ArrowUp":
          get().setFormulaSignatureOptionIndex(
            (optionState.activeIndex + optionState.options.length - 1) % optionState.options.length,
          );
          return true;
        case "Enter":
        case "Tab":
          return get().applyFormulaSignatureOption(
            optionState.options[optionState.activeIndex]?.value ?? "",
          );
        default:
          return false;
      }
    },
    handleGridKey: (input) => {
      const handled = interaction.handleGridKey(input);
      if (handled) {
        if (!shouldPreserveClipboardOverlayForGridKey(input)) {
          hideClipboardOverlay();
        }
      }
      return handled;
    },
    handleEditorKey: (input, surface) => {
      const handled = interaction.handleEditorKey(input, surface);
      if (handled) {
        hideClipboardOverlay();
      }
      return handled;
    },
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
    isFormulaMode: () => session.isFormulaMode(),
    isAtRefInsertPoint: () => session.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => {
      session.insertFormulaRef(coord);
      hideClipboardOverlay();
    },
    extendFormulaRef: (coord) => {
      session.extendFormulaRef(coord);
      hideClipboardOverlay();
    },
    moveFormulaRef: (dRow, dCol, extend) => {
      session.moveFormulaRef(dRow, dCol, extend);
      hideClipboardOverlay();
    },
    finishFormulaRef: () => {
      session.finishFormulaRef();
      hideClipboardOverlay();
    },
  };
}
