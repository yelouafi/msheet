import { useMemo } from "react";
import {
  handleEditorKey,
  shouldCommitCellEditorBlur,
} from "../store/editor-session-model";
import { handleFormulaAssistKey } from "../store/formula-assist-model";

export function useEditorKeyboardStoreBridge() {
  return useMemo(
    () => ({
      handleEditorKey,
      handleFormulaAssistKey,
      shouldCommitCellEditorBlur,
    }),
    [],
  );
}
