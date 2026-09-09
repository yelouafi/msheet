import {
  useMemo,
} from "react";
import type {
  CellCoord,
  FormulaAutocompleteResult,
  FormulaSignatureHelpResult,
  SpreadsheetNameBoxCommand,
  SpreadsheetNameBoxCommitResult,
  WorkbookNameBoxCommitResult,
} from "./spreadsheet-ui-session";
import type { DisplayLanguageSetting } from "./display-language";
import type { KeyboardTarget } from "@msheet/interaction";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  commitEdit,
  editorKeyboardActions,
  getFormulaArgumentSeparator,
  getFormulaAssistModel,
  getFormulaBarDisplayValue,
  setEditorSelection,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
  startEditing,
  updateEditValue as dispatchUpdateEditValue,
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
  cancelEdit: () => void;
  commitEdit: () => boolean;
  commitNameBoxValue: (value: string) => WorkbookNameBoxCommitResult | Promise<WorkbookNameBoxCommitResult>;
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

function getBinding() {
  return getSpreadsheetSessionRuntimeBinding();
}

function createFormulaBarViewModel(): FormulaBarViewModel {
  const { interaction, session } = getBinding();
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
    nameBoxDisplay: session.selection.getNameBoxLabel(),
  };
}

function subscribeFormulaBarViewModel(listener: () => void): () => void {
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
  dispatchUpdateEditValue(value, selectionStart, selectionEnd, true);
}

function dispatchNameBoxCommand(
  command: SpreadsheetNameBoxCommand,
): SpreadsheetNameBoxCommitResult {
  const { interaction, session } = getBinding();
  const result = session.goTo.dispatchNameBoxCommand(command);
  if (result.ok && result.mode === "goTo") {
    interaction.focusGrid();
  }
  return result;
}

function commitNameBoxValue(value: string): SpreadsheetNameBoxCommitResult {
  return dispatchNameBoxCommand({
    kind: "commitNameBoxValue",
    value,
  });
}

function startEditingAtSelection(start: number, end: number = start): void {
  startEditing();
  setEditorSelection(start, end);
}

function cancelEdit(): void {
  getBinding().session.editor.cancelEdit();
}

export function useFormulaBarModel(): FormulaBarModel {
  const viewModel = useFocusedExternalModel(
    subscribeFormulaBarViewModel,
    createFormulaBarViewModel,
  );
  const actions = useMemo<FormulaBarActions>(() => ({
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    cancelEdit,
    commitEdit,
    commitNameBoxValue,
    keyboard: editorKeyboardActions,
    setEditorSelection,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
    startEditingAtSelection,
    updateEditValue,
  }), []);

  return {
    actions,
    viewModel,
  };
}
