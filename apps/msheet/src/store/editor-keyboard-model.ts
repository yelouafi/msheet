import {
  handleEditorKey,
  shouldCommitCellEditorBlur,
} from "./editor-session-model";
import { handleFormulaAssistKey } from "./formula-assist-model";
import type {
  EditorSurface,
  KeyInput,
} from "./spreadsheet-runtime";

export interface EditorKeyboardActions {
  handleEditorKey: (input: KeyInput, surface: EditorSurface) => boolean;
  handleFormulaAssistKey: (key: string) => boolean;
  shouldCommitCellEditorBlur: () => boolean;
}

export const editorKeyboardActions: EditorKeyboardActions = {
  handleEditorKey,
  handleFormulaAssistKey,
  shouldCommitCellEditorBlur,
};
