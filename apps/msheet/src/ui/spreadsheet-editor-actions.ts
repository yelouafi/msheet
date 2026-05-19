import type {
  EditorSurface,
  KeyInput,
} from "@msheet/interaction";
import type { CellCoord } from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

export interface EditorKeyboardActions {
  handleEditorKey: (input: KeyInput, surface: EditorSurface) => boolean;
  handleFormulaAssistKey: (key: string) => boolean;
  shouldCommitCellEditorBlur: () => boolean;
}

function getBinding() {
  return getSpreadsheetSessionRuntimeBinding();
}

export function startEditing(initialValue?: string): void {
  const { interaction, session } = getBinding();
  session.startEditing(initialValue);
  interaction.focusEditor();
  session.dismissClipboardOverlay();
}

export function setEditValue(value: string): void {
  const { session } = getBinding();
  session.setEditValue(value);
  session.dismissClipboardOverlay();
}

export function setEditorSelection(
  start: number,
  end: number = start,
  preserveFormulaAutocomplete = false,
): void {
  const { session } = getBinding();
  const state = session.getState();
  if (state.editorSelectionStart === start && state.editorSelectionEnd === end) {
    return;
  }
  session.setEditorSelection(start, end, preserveFormulaAutocomplete);
  session.dismissClipboardOverlay();
}

export function commitEdit(): void {
  const { session } = getBinding();
  session.commitEdit();
  session.dismissClipboardOverlay();
}

export function doubleClickCell(coord: CellCoord): void {
  const { interaction, session } = getBinding();
  session.doubleClickCell(coord);
  interaction.focusEditor();
  session.dismissClipboardOverlay();
}

export function handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
  const { interaction, session } = getBinding();
  const handled = interaction.handleEditorKey(input, surface);
  if (handled) session.dismissClipboardOverlay();
  return handled;
}

export function shouldCommitCellEditorBlur(): boolean {
  const { session } = getBinding();
  const state = session.getState();
  return !!state.editingCell && !session.isFormulaMode();
}

export function getFormulaAssistModel() {
  return getBinding().session.getFormulaAssistModel();
}

export function getFormulaArgumentSeparator(): string {
  return getBinding().session.getFormulaArgumentSeparator();
}

export function getFormulaBarDisplayValue(): string {
  return getBinding().session.getFormulaBarDisplayValue();
}

export function setFormulaAutocompleteIndex(index: number): void {
  getBinding().session.setFormulaAutocompleteIndex(index);
}

export function setFormulaSignatureOptionIndex(index: number): void {
  getBinding().session.setFormulaSignatureOptionIndex(index);
}

export function applyFormulaAutocomplete(index?: number): boolean {
  const { session } = getBinding();
  const applied = session.applyFormulaAutocomplete(index);
  if (applied) session.dismissClipboardOverlay();
  return applied;
}

export function applyFormulaSignatureOption(value: string): boolean {
  const { session } = getBinding();
  const applied = session.applyFormulaSignatureOption(value);
  if (applied) session.dismissClipboardOverlay();
  return applied;
}

export function handleFormulaAssistKey(key: string): boolean {
  const { session } = getBinding();
  const handled = session.handleFormulaAssistKey({ key });
  if (handled && (key === "Enter" || key === "Tab")) {
    session.dismissClipboardOverlay();
  }
  return handled;
}

export const editorKeyboardActions: EditorKeyboardActions = {
  handleEditorKey,
  handleFormulaAssistKey,
  shouldCommitCellEditorBlur,
};
