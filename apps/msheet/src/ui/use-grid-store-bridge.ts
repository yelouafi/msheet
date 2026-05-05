import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  createCellDisplayResolver,
  type CellCoord,
  type CellDisplayResolver,
} from "./spreadsheet-ui-session";

export interface GridStoreBridge {
  activeSheetCellsKey: string;
  activeSheetColumnWidthsKey: string;
  activeSheetHiddenColumnsKey: string;
  activeSheetHiddenRowsKey: string;
  activeSheetId: string;
  activeSheetMergesKey: string;
  cols: number;
  editingCell: CellCoord | null;
  resolveMeasuredDisplay: CellDisplayResolver;
  rows: number;
}

export function useGridStoreBridge(): GridStoreBridge {
  const rows = useSpreadsheetStore((s) => s.config.rows);
  const cols = useSpreadsheetStore((s) => s.config.cols);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const locale = useSpreadsheetStore((s) => s.locale);
  const functionLanguage = useSpreadsheetStore((s) => s.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((s) => s.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((s) => s.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((s) => s.thousandsSeparator);
  const editingCell = useSpreadsheetStore((s) => s.editingCell);
  const activeSheetCellsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.cells ?? {}),
  );
  const activeSheetColumnWidthsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.columnWidths ?? {}),
  );
  const activeSheetHiddenColumnsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenColumns ?? {}),
  );
  const activeSheetHiddenRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenRows ?? {}),
  );
  const activeSheetMergesKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.merges ?? {}),
  );
  const resolveMeasuredDisplay = useMemo(
    () => createCellDisplayResolver(
      locale,
      dateOrderPreference,
      decimalSeparator,
      thousandsSeparator,
      functionLanguage,
    ),
    [
      activeSheetCellsKey,
      activeSheetId,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    ],
  );

  return {
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    cols,
    editingCell,
    resolveMeasuredDisplay,
    rows,
  };
}
