import {
  useCallback,
  useMemo,
} from "react";
import type {
  DelimitedTextDelimiter,
  SpreadsheetDelimitedTextExportResult,
  SpreadsheetDelimitedTextImportResult,
} from "./spreadsheet-ui-session";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface DelimitedTextActions {
  exportActiveSheet: (delimiter: DelimitedTextDelimiter) => SpreadsheetDelimitedTextExportResult;
  importRows: (
    sheetName: string,
    rows: readonly (readonly string[])[],
  ) => SpreadsheetDelimitedTextImportResult;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

export function useDelimitedTextActions(): DelimitedTextActions {
  const returnFocusToGrid = useGridFocusReturn();
  const importRows = useCallback(
    (sheetName: string, rows: readonly (readonly string[])[]) => {
      const result = getSession().delimitedText.importRows({ sheetName, rows });
      returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );
  const exportActiveSheet = useCallback(
    (delimiter: DelimitedTextDelimiter) => {
      const result = getSession().delimitedText.exportActiveSheet({ delimiter });
      returnFocusToGrid();
      return result;
    },
    [returnFocusToGrid],
  );

  return useMemo(() => ({
    exportActiveSheet,
    importRows,
  }), [exportActiveSheet, importRows]);
}
