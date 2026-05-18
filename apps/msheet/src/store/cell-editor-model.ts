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
import { getDisplayLanguage } from "./display-language-model";
import { interaction, session, type KeyboardTarget } from "./spreadsheet-runtime";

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
