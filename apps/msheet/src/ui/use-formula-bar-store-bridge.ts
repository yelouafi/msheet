import {
  useFormulaAutocomplete,
  useFormulaSignatureHelp,
  useFormulaSignatureOptionIndex,
} from "../store/formula-editor-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFormulaBarStoreBridge() {
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const editValue = useSpreadsheetStore((state) => state.editValue);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingSheetId = useSpreadsheetStore((state) => state.editingSheetId);
  const keyboardTarget = useSpreadsheetStore((state) => state.keyboardTarget);
  const displayLanguage = useSpreadsheetStore((state) => state.displayLanguage);
  const displayValue = useSpreadsheetStore((state) => state.getFormulaBarDisplayValue());
  const nameBoxDisplay = useSpreadsheetStore((state) => state.getSelectionNameBoxLabel());
  const argumentSeparator = useSpreadsheetStore((state) => state.getFormulaArgumentSeparator());
  const defineNamedRange = useSpreadsheetStore((state) => state.defineNamedRange);
  const selectNamedRange = useSpreadsheetStore((state) => state.selectNamedRange);
  const setEditValue = useSpreadsheetStore((state) => state.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((state) => state.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((state) => state.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((state) => state.setEditorSelection);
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
  const startEditing = useSpreadsheetStore((state) => state.startEditing);
  const {
    result: formulaAutocomplete,
    activeIndex: activeFormulaAutocompleteIndex,
  } = useFormulaAutocomplete();
  const formulaSignatureHelp = useFormulaSignatureHelp();
  const activeFormulaSignatureOptionIndex = useFormulaSignatureOptionIndex(formulaSignatureHelp);

  return {
    activeFormulaAutocompleteIndex,
    activeFormulaSignatureOptionIndex,
    activeSheetId,
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    argumentSeparator,
    defineNamedRange,
    displayLanguage,
    displayValue,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    formulaAutocomplete,
    formulaSignatureHelp,
    keyboardTarget,
    nameBoxDisplay,
    selectNamedRange,
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
    startEditing,
  };
}
