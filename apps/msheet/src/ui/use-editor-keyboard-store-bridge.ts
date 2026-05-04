import { useMemo } from "react";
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
      handleFormulaAutocompleteKey: (key: string): boolean => (
        useSpreadsheetStore.getState().handleFormulaAutocompleteKey({ key })
      ),
      shouldCommitCellEditorBlur: (): boolean => {
        const store = useSpreadsheetStore.getState();
        return !!store.editingCell && !store.isFormulaMode();
      },
    }),
    [],
  );
}
