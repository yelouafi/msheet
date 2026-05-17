import { getFormulaAssistModel } from "../store/formula-assist-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFormulaBarStoreBridge() {
  const store = useSpreadsheetStore();
  const formulaAssist = getFormulaAssistModel();

  return {
    activeFormulaAutocompleteIndex: formulaAssist.autocomplete.activeIndex,
    activeFormulaSignatureOptionIndex: formulaAssist.signatureHelp.activeOptionIndex,
    activeSheetId: store.activeSheetId,
    applyFormulaAutocomplete: store.applyFormulaAutocomplete,
    applyFormulaSignatureOption: store.applyFormulaSignatureOption,
    argumentSeparator: formulaAssist.argumentSeparator,
    defineNamedRange: store.defineNamedRange,
    displayLanguage: store.displayLanguage,
    displayValue: store.getFormulaBarDisplayValue(),
    editingCell: store.editingCell,
    editingSheetId: store.editingSheetId,
    editorSelectionEnd: store.editorSelectionEnd,
    editorSelectionStart: store.editorSelectionStart,
    editValue: store.editValue,
    formulaAutocomplete: formulaAssist.autocomplete.result,
    formulaSignatureHelp: formulaAssist.signatureHelp.result,
    goTo: store.goTo,
    keyboardTarget: store.keyboardTarget,
    nameBoxDisplay: store.getSelectionNameBoxLabel(),
    setEditorSelection: store.setEditorSelection,
    setEditValue: store.setEditValue,
    setFormulaAutocompleteIndex: store.setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex: store.setFormulaSignatureOptionIndex,
    startEditing: store.startEditing,
  };
}
