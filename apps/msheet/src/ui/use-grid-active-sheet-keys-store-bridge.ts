import { useSpreadsheetStore } from "../store/spreadsheet-store";

export interface GridActiveSheetKeysStoreBridge {
  activeSheetCellsKey: string;
  activeSheetColumnWidthsKey: string;
  activeSheetHiddenColumnsKey: string;
  activeSheetHiddenRowsKey: string;
  activeSheetId: string;
  activeSheetMergesKey: string;
}

export function useGridActiveSheetKeysStoreBridge(): GridActiveSheetKeysStoreBridge {
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const activeSheetCellsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.cells ?? {}),
  );
  const activeSheetColumnWidthsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.columnWidths ?? {}),
  );
  const activeSheetHiddenColumnsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenColumns ?? {}),
  );
  const activeSheetHiddenRowsKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.hiddenRows ?? {}),
  );
  const activeSheetMergesKey = useSpreadsheetStore((state) =>
    JSON.stringify(state.sheets[state.activeSheetId]?.merges ?? {}),
  );

  return {
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
  };
}
