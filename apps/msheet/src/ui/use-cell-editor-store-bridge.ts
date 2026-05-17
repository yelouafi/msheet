import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
} from "../store/formula-assist-model";

export function useCellEditorStoreBridge() {
  const editValue = useSpreadsheetStore((state) => state.editValue);
  const setEditValue = useSpreadsheetStore((state) => state.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((state) => state.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((state) => state.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((state) => state.setEditorSelection);
  const commitEdit = useSpreadsheetStore((state) => state.commitEdit);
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
