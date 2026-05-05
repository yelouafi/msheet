import { useMemo } from "react";
import { useSpreadsheetStore } from "../../store/spreadsheet-store";
import type { GridLayoutMetrics } from "../spreadsheet-ui-layout";
import { buildSheetLayoutMetrics } from "./sheet-layout";

export function useActiveSheetLayoutMetrics(): GridLayoutMetrics {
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

  return useMemo(
    () => buildSheetLayoutMetrics(rows, cols, {
      columnWidths: JSON.parse(columnWidthsKey) as Record<number, number>,
      rowHeights: JSON.parse(rowHeightsKey) as Record<number, number>,
      hiddenColumns: JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
      hiddenRows: JSON.parse(hiddenRowsKey) as Record<number, boolean>,
      filteredRows: JSON.parse(filteredRowsKey) as Record<number, boolean>,
    }),
    [activeSheetId, cols, columnWidthsKey, filteredRowsKey, hiddenColumnsKey, hiddenRowsKey, rowHeightsKey, rows],
  );
}
