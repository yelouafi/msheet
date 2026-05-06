import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridResizeAxis } from "./grid-resize-types";

export function useGridResizeStoreBridge() {
  return useMemo(
    () => ({
      cellReader: {
        createReadContext: createGridCellReadContext,
        getCellReadModel: getGridCellReadModel,
      },
      getActiveSheetId: (): string => useSpreadsheetStore.getState().activeSheetId,
      getActiveSheetRowHeights: (sheetId: string): Record<number, number> | null => {
        const state = useSpreadsheetStore.getState();
        if (state.activeSheetId !== sheetId) return null;

        return state.sheets[sheetId]?.rowHeights ?? null;
      },
      getResizeTargetIndexes: (
        axis: GridResizeAxis,
        index: number,
        rows: number,
        cols: number,
      ): number[] => {
        const { selection } = useSpreadsheetStore.getState();
        const targetIndexes = new Set<number>();

        for (const range of selection.ranges) {
          const startRow = Math.min(range.start.row, range.end.row);
          const endRow = Math.max(range.start.row, range.end.row);
          const startCol = Math.min(range.start.col, range.end.col);
          const endCol = Math.max(range.start.col, range.end.col);

          if (axis === "column") {
            if (startRow !== 0 || endRow !== rows - 1) continue;
            for (let col = startCol; col <= endCol; col++) {
              targetIndexes.add(col);
            }
            continue;
          }

          if (startCol !== 0 || endCol !== cols - 1) continue;
          for (let row = startRow; row <= endRow; row++) {
            targetIndexes.add(row);
          }
        }

        if (!targetIndexes.has(index)) {
          return [index];
        }

        return [...targetIndexes].sort((a, b) => a - b);
      },
      hasActiveSheet: (): boolean => {
        const state = useSpreadsheetStore.getState();
        return !!state.sheets[state.activeSheetId];
      },
      setColumnWidth: (col: number, width: number) => {
        useSpreadsheetStore.getState().setColumnWidth(col, width);
      },
      setColumnWidths: (cols: number[], width: number) => {
        const state = useSpreadsheetStore.getState();
        for (const col of cols) {
          state.setColumnWidth(col, width);
        }
      },
      setRowHeight: (row: number, height: number) => {
        useSpreadsheetStore.getState().setRowHeight(row, height);
      },
      setRowHeights: (rows: number[], height: number) => {
        const state = useSpreadsheetStore.getState();
        for (const row of rows) {
          state.setRowHeight(row, height);
        }
      },
    }),
    [],
  );
}

export type GridResizeStoreBridge = ReturnType<typeof useGridResizeStoreBridge>;
