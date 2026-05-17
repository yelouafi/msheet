import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useCellEditorStoreBridge() {
  const editValue = useSpreadsheetStore((state) => state.editValue);
  const setEditValue = useSpreadsheetStore((state) => state.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((state) => state.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((state) => state.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((state) => state.setEditorSelection);
  const commitEdit = useSpreadsheetStore((state) => state.commitEdit);
  const keyboardTarget = useSpreadsheetStore((state) => state.keyboardTarget);
  const displayLanguage = useSpreadsheetStore((state) => state.displayLanguage);
  const setFormulaAutocompleteIndex = useSpreadsheetStore(
    (state) => state.setFormulaAutocompleteIndex,
  );
  const applyFormulaAutocomplete = useSpreadsheetStore(
    (state) => state.applyFormulaAutocomplete,
  );
  const applyFormulaSignatureOption = useSpreadsheetStore(
    (state) => state.applyFormulaSignatureOption,
  );
  const setFormulaSignatureOptionIndex = useSpreadsheetStore(
    (state) => state.setFormulaSignatureOptionIndex,
  );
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
