import { useSpreadsheetStore } from "../../store/spreadsheet-store";

export function useActiveSheetLayoutStoreBridge() {
  const rows = useSpreadsheetStore((s) => s.config.rows);
  const cols = useSpreadsheetStore((s) => s.config.cols);
  const activeSheetId = useSpreadsheetStore((s) => s.activeSheetId);
  const columnWidthsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.columnWidths ?? {}),
  );
  const rowHeightsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.rowHeights ?? {}),
  );
  const hiddenColumnsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenColumns ?? {}),
  );
  const hiddenRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.hiddenRows ?? {}),
  );
  const filteredRowsKey = useSpreadsheetStore((s) =>
    JSON.stringify(s.sheets[s.activeSheetId]?.filteredRows ?? {}),
  );

  return {
    activeSheetId,
    cols,
    columnWidthsKey,
    filteredRowsKey,
    hiddenColumnsKey,
    hiddenRowsKey,
    rowHeightsKey,
    rows,
  };
}
