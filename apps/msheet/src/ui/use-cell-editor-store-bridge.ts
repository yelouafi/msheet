import {
  useFormulaArgumentSeparator,
  useFormulaAutocomplete,
  useFormulaRefTextSegments,
  useFormulaSignatureHelp,
  useFormulaSignatureOptionIndex,
} from "../store/formula-editor-selectors";
import {
  useVisibleEditingCellData,
  useVisibleEditingCellMergeBounds,
} from "../store/cell-editor-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useCellEditorStoreBridge() {
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const editValue = useSpreadsheetStore((state) => state.editValue);
  const setEditValue = useSpreadsheetStore((state) => state.setEditValue);
  const editorSelectionStart = useSpreadsheetStore((state) => state.editorSelectionStart);
  const editorSelectionEnd = useSpreadsheetStore((state) => state.editorSelectionEnd);
  const setEditorSelection = useSpreadsheetStore((state) => state.setEditorSelection);
  const commitEdit = useSpreadsheetStore((state) => state.commitEdit);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingSheetId = useSpreadsheetStore((state) => state.editingSheetId);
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
  const formulaRefTextSegments = useFormulaRefTextSegments();
  const {
    result: formulaAutocomplete,
    activeIndex: activeFormulaAutocompleteIndex,
  } = useFormulaAutocomplete();
  const formulaSignatureHelp = useFormulaSignatureHelp();
  const activeFormulaSignatureOptionIndex = useFormulaSignatureOptionIndex(formulaSignatureHelp);
  const argumentSeparator = useFormulaArgumentSeparator();
  const bounds = useVisibleEditingCellMergeBounds();
  const cell = useVisibleEditingCellData();

  return {
    activeFormulaAutocompleteIndex,
    activeFormulaSignatureOptionIndex,
    activeSheetId,
    applyFormulaAutocomplete,
    applyFormulaSignatureOption,
    argumentSeparator,
    bounds,
    cell,
    commitEdit,
    displayLanguage,
    editingCell,
    editingSheetId,
    editorSelectionEnd,
    editorSelectionStart,
    editValue,
    formulaAutocomplete,
    formulaRefTextSegments,
    formulaSignatureHelp,
    keyboardTarget,
    setEditorSelection,
    setEditValue,
    setFormulaAutocompleteIndex,
    setFormulaSignatureOptionIndex,
  };
}
