import type {
  EditorSurface,
  KeyInput,
} from "@msheet/interaction";
import type {
  CellCoord,
  SpreadsheetEditorCommand,
  SpreadsheetEditorCommandResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

export interface EditorKeyboardActions {
  handleEditorKey: (input: KeyInput, surface: EditorSurface) => boolean;
  handleFormulaAssistKey: (key: string) => boolean;
  isEditingCell: () => boolean;
  shouldCommitCellEditorBlur: () => boolean;
}

function getBinding() {
  return getSpreadsheetSessionRuntimeBinding();
}

export function dispatchEditorCommand(
  command: SpreadsheetEditorCommand,
): SpreadsheetEditorCommandResult {
  return getBinding().session.editor.dispatch(command);
}

export function startEditing(initialValue?: string): void {
  const { interaction } = getBinding();
  const result = dispatchEditorCommand({
    kind: "startEditing",
    initialValue,
  });
  if (result.handled) {
    interaction.focusEditor();
  }
}

export function setEditValue(value: string): void {
  const { session } = getBinding();
  const state = session.getState();
  dispatchEditorCommand({
    kind: "updateEditValue",
    value,
    selectionStart: state.editorSelectionStart,
    selectionEnd: state.editorSelectionEnd,
  });
}

export function setEditorSelection(
  start: number,
  end: number = start,
  preserveFormulaAutocomplete = false,
): void {
  dispatchEditorCommand({
    kind: "setEditorSelection",
    start,
    end,
    preserveFormulaAutocomplete,
  });
}

export function commitEdit(): boolean {
  const { session } = getBinding();
  const committed = session.editor.commitEdit();
  if (committed) session.clipboard.dismissOverlay();
  return committed;
}

export function doubleClickCell(coord: CellCoord): boolean {
  const { interaction } = getBinding();
  const result = dispatchEditorCommand({
    kind: "doubleClickCell",
    coord,
  });
  if (result.handled) {
    interaction.focusEditor();
  }
  return result.handled;
}

export function handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
  const { interaction, session } = getBinding();
  const handled = interaction.handleEditorKey(input, surface);
  if (handled) session.clipboard.dismissOverlay();
  return handled;
}

export function shouldCommitCellEditorBlur(): boolean {
  const { session } = getBinding();
  const state = session.getState();
  return !!state.editingCell && !session.editor.isFormulaMode();
}

export function isEditingCell(): boolean {
  return Boolean(getBinding().session.getState().editingCell);
}

export function getFormulaAssistModel() {
  return getBinding().session.editor.getFormulaAssistModel();
}

export function getFormulaArgumentSeparator(): string {
  return getBinding().session.editor.getFormulaArgumentSeparator();
}

export function getFormulaBarDisplayValue(): string {
  return getBinding().session.editor.getFormulaBarDisplayValue();
}

export function setFormulaAutocompleteIndex(index: number): void {
  dispatchEditorCommand({
    kind: "setFormulaAutocompleteIndex",
    index,
  });
}

export function setFormulaSignatureOptionIndex(index: number): void {
  dispatchEditorCommand({
    kind: "setFormulaSignatureOptionIndex",
    index,
  });
}

export function applyFormulaAutocomplete(index?: number): boolean {
  return dispatchEditorCommand({
    kind: "applyFormulaAutocomplete",
    index,
  }).handled;
}

export function applyFormulaSignatureOption(value: string): boolean {
  return dispatchEditorCommand({
    kind: "applyFormulaSignatureOption",
    value,
  }).handled;
}

export function handleFormulaAssistKey(key: string): boolean {
  return dispatchEditorCommand({
    kind: "handleFormulaAssistKey",
    key,
  }).handled;
}

export function updateEditValue(
  value: string,
  selectionStart: number,
  selectionEnd: number = selectionStart,
  startIfNotEditing = false,
): boolean {
  return dispatchEditorCommand({
    kind: "updateEditValue",
    value,
    selectionStart,
    selectionEnd,
    startIfNotEditing,
  }).handled;
}

export const editorKeyboardActions: EditorKeyboardActions = {
  handleEditorKey,
  handleFormulaAssistKey,
  isEditingCell,
  shouldCommitCellEditorBlur,
};
