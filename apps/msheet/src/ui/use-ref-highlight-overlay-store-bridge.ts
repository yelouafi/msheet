import { useFormulaRefs } from "../store/formula-editor-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

type FormulaRefs = ReturnType<typeof useFormulaRefs>;

export interface RefHighlightOverlayStoreBridge {
  activeSheetName: string | undefined;
  editingSheetName: string | undefined;
  formulaRefs: FormulaRefs;
}

export function useRefHighlightOverlayStoreBridge(): RefHighlightOverlayStoreBridge {
  const cellFormulaRefs = useFormulaRefs();
  const conditionalFormatInputRefs = useSpreadsheetStore((state) => state.conditionalFormatInputRefs);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const editingSheetId = useSpreadsheetStore((state) => state.editingSheetId);
  const sheets = useSpreadsheetStore((state) => state.sheets);

  const activeSheetName = sheets[activeSheetId]?.name;
  const editingSheetName = editingSheetId ? sheets[editingSheetId]?.name : activeSheetName;
  const formulaRefs = cellFormulaRefs.length > 0
    ? cellFormulaRefs
    : conditionalFormatInputRefs;

  return {
    activeSheetName,
    editingSheetName,
    formulaRefs,
  };
}
