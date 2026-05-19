import {
  useMemo,
} from "react";
import type { DisplayLanguageSetting } from "./display-language";
import type { KeyboardTarget } from "@msheet/interaction";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  commitEdit,
  editorKeyboardActions,
  setEditorSelection,
  setEditValue,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
  type EditorKeyboardActions,
} from "./spreadsheet-editor-actions";
import {
  getDisplayLanguage,
  subscribeDisplayLanguage,
} from "../store/display-language-model";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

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

function createCellEditorViewModel(): CellEditorViewModel {
  const { interaction, session } = getSpreadsheetSessionRuntimeBinding();
  const state = session.getState();

  return {
    displayLanguage: getDisplayLanguage(),
    editorSelectionEnd: state.editorSelectionEnd,
    editorSelectionStart: state.editorSelectionStart,
    editValue: state.editValue,
    keyboardTarget: interaction.getState().keyboardTarget,
  };
}

function subscribeCellEditorViewModel(listener: () => void): () => void {
  const unsubscribeRuntime = subscribeSpreadsheetSessionRuntimeInvalidation(listener);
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

export function useCellEditorModel(): CellEditorModel {
  const viewModel = useFocusedExternalModel(
    subscribeCellEditorViewModel,
    createCellEditorViewModel,
  );
  const actions = useMemo<CellEditorActions>(() => ({
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    commitEdit,
    keyboard: editorKeyboardActions,
    setEditorSelection,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
    updateEditValue,
  }), []);

  return {
    actions,
    viewModel,
  };
}
