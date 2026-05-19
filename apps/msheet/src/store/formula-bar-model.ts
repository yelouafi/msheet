import type {
  CellCoord,
  FormulaAutocompleteResult,
  FormulaSignatureHelpResult,
  SpreadsheetNameBoxCommitResult,
} from "@msheet/session";
import type { DisplayLanguageSetting } from "../ui/display-language";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  getFormulaArgumentSeparator,
  getFormulaAssistModel,
  getFormulaBarDisplayValue,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
} from "./formula-assist-model";
import {
  setEditorSelection,
  setEditValue,
  startEditing,
} from "./editor-session-model";
import {
  editorKeyboardActions,
  type EditorKeyboardActions,
} from "./editor-keyboard-model";
import {
  commitNameBoxValue,
  getSelectionNameBoxLabel,
} from "./formula-name-box-model";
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

export interface FormulaBarViewModel {
  activeFormulaAutocompleteIndex: number;
  activeFormulaSignatureOptionIndex: number;
  activeSheetId: string;
  argumentSeparator: string;
  displayLanguage: DisplayLanguageSetting;
  displayValue: string;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editValue: string;
  formulaAutocomplete: FormulaAutocompleteResult | null;
  formulaSignatureHelp: FormulaSignatureHelpResult | null;
  keyboardTarget: KeyboardTarget;
  nameBoxDisplay: string;
}

export interface FormulaBarActions {
  applyFormulaAutocomplete: (index?: number) => boolean;
  applyFormulaSignatureOption: (value: string) => boolean;
  commitNameBoxValue: (value: string) => SpreadsheetNameBoxCommitResult;
  keyboard: EditorKeyboardActions;
  setEditorSelection: (
    start: number,
    end?: number,
    preserveFormulaAutocomplete?: boolean,
  ) => void;
  setFormulaAutocompleteIndex: (index: number) => void;
  setFormulaSignatureOptionIndex: (index: number) => void;
  startEditingAtSelection: (start: number, end?: number) => void;
  updateEditValue: (
    value: string,
    selectionStart: number,
    selectionEnd?: number,
  ) => void;
}

export interface FormulaBarModel {
  actions: FormulaBarActions;
  viewModel: FormulaBarViewModel;
}

export function createFormulaBarViewModel(): FormulaBarViewModel {
  const state = session.getState();
  const formulaAssist = getFormulaAssistModel();

  return {
    activeFormulaAutocompleteIndex: formulaAssist.autocomplete.activeIndex,
    activeFormulaSignatureOptionIndex: formulaAssist.signatureHelp.activeOptionIndex,
    activeSheetId: state.activeSheetId,
    argumentSeparator: getFormulaArgumentSeparator(),
    displayLanguage: getDisplayLanguage(),
    displayValue: getFormulaBarDisplayValue(),
    editingCell: state.editingCell,
    editingSheetId: state.editingSheetId,
    editorSelectionEnd: state.editorSelectionEnd,
    editorSelectionStart: state.editorSelectionStart,
    editValue: state.editValue,
    formulaAutocomplete: formulaAssist.autocomplete.result,
    formulaSignatureHelp: formulaAssist.signatureHelp.result,
    keyboardTarget: interaction.getState().keyboardTarget,
    nameBoxDisplay: getSelectionNameBoxLabel(),
  };
}

export function subscribeFormulaBarViewModel(listener: () => void): () => void {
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
  if (!session.getState().editingCell) {
    startEditing(value);
  } else {
    setEditValue(value);
  }

  setEditorSelection(selectionStart, selectionEnd, true);
  setFormulaAutocompleteIndex(0);
}

function startEditingAtSelection(start: number, end: number = start): void {
  startEditing();
  setEditorSelection(start, end);
}

export const formulaBarActions: FormulaBarActions = {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  commitNameBoxValue,
  keyboard: editorKeyboardActions,
  setEditorSelection,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
  startEditingAtSelection,
  updateEditValue,
};

export function createFormulaBarModel(): FormulaBarModel {
  return {
    actions: formulaBarActions,
    viewModel: createFormulaBarViewModel(),
  };
}
