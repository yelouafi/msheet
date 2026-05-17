import { useMemo } from "react";
import { handleFormulaAssistKey } from "../store/formula-assist-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

type EditorSurface = "cell" | "formulaBar";

interface EditorKeyInput {
  key: string;
  shift: boolean;
  meta: boolean;
  ctrl: boolean;
  alt: boolean;
}

export function useEditorKeyboardStoreBridge() {
  return useMemo(
    () => ({
      handleEditorKey: (input: EditorKeyInput, surface: EditorSurface): boolean => (
        useSpreadsheetStore.getState().handleEditorKey(input, surface)
      ),
      handleFormulaAssistKey,
      shouldCommitCellEditorBlur: (): boolean => {
        const store = useSpreadsheetStore.getState();
        return !!store.editingCell && !store.isFormulaMode();
      },
    }),
    [],
  );
}
