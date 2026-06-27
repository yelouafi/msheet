import { useCallback } from "react";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import { useGridFocusReturn } from "./use-grid-focus-return";

export function useSheetObjectActions() {
  const returnFocusToGrid = useGridFocusReturn();

  const insertChart = useCallback(() => {
    getSpreadsheetSessionRuntimeBinding().session.sheetObjects.createChartFromSelection();
    returnFocusToGrid();
  }, [returnFocusToGrid]);

  return {
    insertChart,
  };
}
