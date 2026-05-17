import { session } from "./spreadsheet-runtime";

export function shouldCommitCellEditorBlur(): boolean {
  const state = session.getState();
  return !!state.editingCell && !session.isFormulaMode();
}
