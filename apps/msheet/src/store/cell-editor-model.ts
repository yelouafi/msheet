import type { DisplayLanguageSetting } from "../ui/display-language";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
} from "./formula-assist-model";
import {
  commitEdit,
  setEditorSelection,
  setEditValue,
} from "./editor-session-model";
import {
  editorKeyboardActions,
  type EditorKeyboardActions,
} from "./editor-keyboard-model";
import {
  getDisplayLanguage,
  subscribeDisplayLanguage,
} from "./display-language-model";
import {
  interaction,
  session,
  subscribeCurrentSpreadsheetRuntimeInvalidation,
  type KeyboardTarget,
} from "./spreadsheet-runtime";

export interface CellEditorViewModel {
  displayLanguage: DisplayLanguageSetting;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editValue: string;
  keyboardTarget: KeyboardTarget;
}

export interface CellEditorActions {
  applyFormulaAutocomplete: (index?: number) => boolean;
  applyFormulaSignatureOption: (value: string) => boolean;
  commitEdit: () => void;
  keyboard: EditorKeyboardActions;
  setEditorSelection: (
    start: number,
    end?: number,
    preserveFormulaAutocomplete?: boolean,
  ) => void;
  setFormulaAutocompleteIndex: (index: number) => void;
  setFormulaSignatureOptionIndex: (index: number) => void;
  updateEditValue: (
    value: string,
    selectionStart: number,
    selectionEnd?: number,
  ) => void;
}

export interface CellEditorModel {
  actions: CellEditorActions;
  viewModel: CellEditorViewModel;
}

export function createCellEditorViewModel(): CellEditorViewModel {
  const state = session.getState();

  return {
    displayLanguage: getDisplayLanguage(),
    editorSelectionEnd: state.editorSelectionEnd,
    editorSelectionStart: state.editorSelectionStart,
    editValue: state.editValue,
    keyboardTarget: interaction.getState().keyboardTarget,
  };
}

export function subscribeCellEditorViewModel(listener: () => void): () => void {
  const unsubscribeRuntime = subscribeCurrentSpreadsheetRuntimeInvalidation(listener);
  const unsubscribeDisplayLanguage = subscribeDisplayLanguage(listener);

  return () => {
    unsubscribeRuntime();
    unsubscribeDisplayLanguage();
  };
}

function updateEditValue(
  value: string,
  selectionStart: number,
  selectionEnd: number = selectionStart,
): void {
  setEditValue(value);
  setEditorSelection(selectionStart, selectionEnd, true);
  setFormulaAutocompleteIndex(0);
}

export const cellEditorActions: CellEditorActions = {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  commitEdit,
  keyboard: editorKeyboardActions,
  setEditorSelection,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
  updateEditValue,
};

export function createCellEditorModel(): CellEditorModel {
  return {
    actions: cellEditorActions,
    viewModel: createCellEditorViewModel(),
  };
}
