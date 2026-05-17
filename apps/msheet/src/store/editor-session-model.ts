import { interaction, session, type EditorSurface, type KeyInput } from "./spreadsheet-runtime";

export function startEditing(initialValue?: string): void {
  session.startEditing(initialValue);
  interaction.focusEditor();
  session.dismissClipboardOverlay();
}

export function setEditValue(value: string): void {
  session.setEditValue(value);
  session.dismissClipboardOverlay();
}

export function setEditorSelection(
  start: number,
  end: number = start,
  preserveFormulaAutocomplete = false,
): void {
  const state = session.getState();
  if (state.editorSelectionStart === start && state.editorSelectionEnd === end) {
    return;
  }
  session.setEditorSelection(start, end, preserveFormulaAutocomplete);
  session.dismissClipboardOverlay();
}

export function commitEdit(): void {
  session.commitEdit();
  session.dismissClipboardOverlay();
}

export function handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
  const handled = interaction.handleEditorKey(input, surface);
  if (handled) session.dismissClipboardOverlay();
  return handled;
}

export function shouldCommitCellEditorBlur(): boolean {
  const state = session.getState();
  return !!state.editingCell && !session.isFormulaMode();
}
