import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  commitEdit,
  setEditorSelection,
  setEditValue,
} from "../store/editor-session-model";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
} from "../store/formula-assist-model";

export function useCellEditorStoreBridge() {
  const editValue = useSpreadsheetStore((state) => state.editValue);
  const editorSelectionStart = useSpreadsheetStore((state) => state.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((state) => state.editorSelectionEnd);
  const keyboardTarget = useSpreadsheetStore((state) => state.keyboardTarget);
  const displayLanguage = useSpreadsheetStore((state) => state.displayLanguage);
  return {
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    commitEdit,
    displayLanguage,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    keyboardTarget,
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
  };
}
