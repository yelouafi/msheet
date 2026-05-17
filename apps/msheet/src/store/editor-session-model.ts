import { interaction, session, type EditorSurface, type KeyInput } from "./spreadsheet-runtime";

export function handleEditorKey(input: KeyInput, surface: EditorSurface): boolean {
  const handled = interaction.handleEditorKey(input, surface);
  if (handled) session.dismissClipboardOverlay();
  return handled;
}

export function shouldCommitCellEditorBlur(): boolean {
  const state = session.getState();
  return !!state.editingCell && !session.isFormulaMode();
}
