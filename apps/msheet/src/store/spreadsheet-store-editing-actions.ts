import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { interaction, session, type KeyInput } from "./spreadsheet-runtime";

type SetSpreadsheetStoreState = (
  partial: Partial<SpreadsheetStore> | ((state: SpreadsheetStore) => Partial<SpreadsheetStore>),
) => void;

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
  | "setConditionalFormatInputRefs"
>;

interface SpreadsheetStoreEditingActionDeps {
  set: SetSpreadsheetStoreState;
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
  set,
  get,
  hideClipboardOverlay,
}: SpreadsheetStoreEditingActionDeps): SpreadsheetStoreEditingActions {
  const resetFormulaAutocomplete = () => set({ formulaAutocompleteIndex: -1 });
  const resetFormulaSignatureOptions = () => set({ formulaSignatureOptionIndex: -1 });
  const resetFormulaAssist = () => set({
    formulaAutocompleteIndex: -1,
    formulaSignatureOptionIndex: -1,
  });

  const getFormulaAutocompleteResult = () => {
    const state = get();
    if (!state.formulaReady || state.formulaAutocompleteIndex < 0) return null;
    return session.getFormulaAutocompleteResult();
  };

  const getFormulaSignatureOptionState = () => {
    const state = get();
    if (!state.formulaReady) return null;
    return session.getFormulaSignatureOptionState(state.formulaSignatureOptionIndex);
  };

  return {
    startEditing: (initialValue?) => {
      session.startEditing(initialValue);
      interaction.focusEditor();
      resetFormulaAssist();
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
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    setEditorSelection: (start, end, preserveFormulaAutocomplete = false) => {
      const nextEnd = end ?? start;
      const state = get();
      if (state.editorSelectionStart === start && state.editorSelectionEnd === nextEnd) {
        return;
      }
      session.setEditorSelection(start, nextEnd);
      if (!preserveFormulaAutocomplete) {
        resetFormulaAssist();
      } else {
        resetFormulaSignatureOptions();
      }
      hideClipboardOverlay();
    },
    commitEdit: () => {
      session.commitEdit();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    cancelEdit: () => {
      session.cancelEdit();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    focusGrid: () => interaction.focusGrid(),
    focusEditor: (start, end) => {
      interaction.focusEditor(start, end);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    insertText: (text) => {
      session.insertText(text);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    getSelectionLabel: () => session.getSelectionLabel(),
    getSelectionNameBoxLabel: () => session.getSelectionNameBoxLabel(),
    getFormulaArgumentSeparator: () => session.getFormulaArgumentSeparator(),
    getFormulaBarDisplayValue: () => session.getFormulaBarDisplayValue(),
    setFormulaAutocompleteIndex: (index) => {
      set({
        formulaAutocompleteIndex: Math.max(0, index),
        formulaSignatureOptionIndex: -1,
      });
    },
    setFormulaSignatureOptionIndex: (index) => {
      set({
        formulaSignatureOptionIndex: Math.max(0, index),
        formulaAutocompleteIndex: -1,
      });
    },
    applyFormulaAutocomplete: (index) => {
      const selectedIndex = index ?? get().formulaAutocompleteIndex;
      if (selectedIndex < 0) return false;

      const result = getFormulaAutocompleteResult();
      const suggestion = result?.suggestions[
        Math.max(0, Math.min(result.suggestions.length - 1, selectedIndex))
      ];
      const applied = session.applyFormulaAutocomplete(selectedIndex);
      if (!applied) return false;
      if (suggestion?.continueAutocomplete && session.getFormulaAutocompleteResult()) {
        set({
          formulaAutocompleteIndex: 0,
          formulaSignatureOptionIndex: -1,
        });
      } else {
        resetFormulaAssist();
      }
      hideClipboardOverlay();
      return true;
    },
    applyFormulaSignatureOption: (value) => {
      if (!get().formulaReady) return false;
      const applied = session.applyFormulaSignatureOption(value);
      if (!applied) return false;
      resetFormulaAssist();
      hideClipboardOverlay();
      return true;
    },
    dismissFormulaAutocomplete: () => {
      resetFormulaAutocomplete();
    },
    handleFormulaAutocompleteKey: (input) => {
      const result = getFormulaAutocompleteResult();
      if (result && result.suggestions.length > 0) {
        switch (input.key) {
          case "ArrowDown":
            set((state) => ({
              formulaAutocompleteIndex: (state.formulaAutocompleteIndex + 1) % result.suggestions.length,
            }));
            return true;
          case "ArrowUp":
            set((state) => ({
              formulaAutocompleteIndex:
                (state.formulaAutocompleteIndex + result.suggestions.length - 1) % result.suggestions.length,
            }));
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
        resetFormulaAssist();
        if (!shouldPreserveClipboardOverlayForGridKey(input)) {
          hideClipboardOverlay();
        }
      }
      return handled;
    },
    handleEditorKey: (input, surface) => {
      const handled = interaction.handleEditorKey(input, surface);
      if (handled) {
        resetFormulaAssist();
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
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    isFormulaMode: () => session.isFormulaMode(),
    isAtRefInsertPoint: () => session.isAtRefInsertPoint(),
    insertFormulaRef: (coord) => {
      session.insertFormulaRef(coord);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    extendFormulaRef: (coord) => {
      session.extendFormulaRef(coord);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    moveFormulaRef: (dRow, dCol, extend) => {
      session.moveFormulaRef(dRow, dCol, extend);
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    finishFormulaRef: () => {
      session.finishFormulaRef();
      resetFormulaAssist();
      hideClipboardOverlay();
    },
    setConditionalFormatInputRefs: (refs) => {
      set({
        conditionalFormatInputRefs: refs.map((ref) => ({
          ...ref,
          cells: ref.cells.map((cell) => ({ ...cell })),
        })),
      });
    },
  };
}
