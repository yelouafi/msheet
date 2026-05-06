import { useMemo } from "react";
import type { GridLayoutMetrics } from "../spreadsheet-ui-layout";
import { buildSheetLayoutMetrics } from "./sheet-layout";
import { useActiveSheetLayoutStoreBridge } from "./use-active-sheet-layout-store-bridge";

export function useActiveSheetLayoutMetrics(): GridLayoutMetrics {
  const {
    activeSheetId,
    cols,
    columnWidthsKey,
    filteredRowsKey,
    hiddenColumnsKey,
    hiddenRowsKey,
    rowHeightsKey,
    rows,
  } = useActiveSheetLayoutStoreBridge();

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
