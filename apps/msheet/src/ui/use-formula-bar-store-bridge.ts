import {
  applyFormulaAutocomplete,
  applyFormulaSignatureOption,
  getFormulaArgumentSeparator,
  getFormulaAssistModel,
  getFormulaBarDisplayValue,
  setFormulaAutocompleteIndex,
  setFormulaSignatureOptionIndex,
} from "../store/formula-assist-model";
import {
  setEditorSelection,
  setEditValue,
  startEditing,
} from "../store/editor-session-model";
import { getSelectionNameBoxLabel } from "../store/selection-display-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFormulaBarStoreBridge() {
  const store = useSpreadsheetStore();
  const formulaAssist = getFormulaAssistModel();

  return {
    activeFormulaAutocompleteIndex: formulaAssist.autocomplete.activeIndex,
    activeFormulaSignatureOptionIndex: formulaAssist.signatureHelp.activeOptionIndex,
    activeSheetId: store.activeSheetId,
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    argumentSeparator: getFormulaArgumentSeparator(),
    defineNamedRange: store.defineNamedRange,
    displayLanguage: store.displayLanguage,
    displayValue: getFormulaBarDisplayValue(),
    editingCell: store.editingCell,
    editingSheetId: store.editingSheetId,
    editorSelectionEnd: store.editorSelectionEnd,
    editorSelectionStart: store.editorSelectionStart,
    editValue: store.editValue,
    formulaAutocomplete: formulaAssist.autocomplete.result,
    formulaSignatureHelp: formulaAssist.signatureHelp.result,
    goTo: store.goTo,
    keyboardTarget: store.keyboardTarget,
    nameBoxDisplay: getSelectionNameBoxLabel(),
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
    startEditing,
  };
}
