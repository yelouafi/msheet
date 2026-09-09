import {
  summarizeStatusBarCells,
  type StatusBarCellSample,
  type SpreadsheetStatusBarSelectionReadModel,
} from "./status-bar-summary";
export type { SpreadsheetStatusBarSelectionReadModel } from "./status-bar-summary";
import { normalizeBounds } from "@msheet/core/bounds";
import { parseKey } from "@msheet/core/cell-address";
import type { CellValue, SelectionState } from "@msheet/core/types";
import { materializeFormulaResult } from "@msheet/formula/reference-value";
import type { SpreadsheetEngine } from "@msheet/workbook";

const MAX_DENSE_STATUS_SCAN_CELLS = 10_000;
const MAX_SPARSE_STATUS_SCAN_CELLS = 10_000;
const MAX_STATUS_SELECTION_RANGES = 128;

export interface SpreadsheetStatusBarReadModel {
  /** True when producing exact summaries would exceed the bounded scan budget. */
  limitReached?: boolean;
  mode: "edit" | "ready";
  selection: SpreadsheetStatusBarSelectionReadModel | null;
}

export interface StatusBarSessionContext {
  readonly engine: SpreadsheetEngine;
  getState(): {
    activeSheetId: string;
    editingCell: { row: number; col: number } | null;
    selection: SelectionState;
  };
}

export interface SpreadsheetStatusBarSessionApi {
  getReadModel(): SpreadsheetStatusBarReadModel;
}

export class StatusBarSessionFacet implements SpreadsheetStatusBarSessionApi {
  constructor(private readonly context: StatusBarSessionContext) {}

  getReadModel(): SpreadsheetStatusBarReadModel {
    const state = this.context.getState();
    const document = this.context.engine.getState();
    const sheet = document.sheets[state.activeSheetId];
    const mode = state.editingCell ? "edit" : "ready";
    if (!sheet) return { mode, selection: null };
    if (state.selection.ranges.length > MAX_STATUS_SELECTION_RANGES) {
      return { limitReached: true, mode, selection: null };
    }

    const boundedRanges = state.selection.ranges.flatMap((range) => {
      const bounds = normalizeBounds(range);
      const startRow = Math.max(bounds.topLeft.row, 0);
      const endRow = Math.min(bounds.bottomRight.row, document.config.rows - 1);
      const startCol = Math.max(bounds.topLeft.col, 0);
      const endCol = Math.min(bounds.bottomRight.col, document.config.cols - 1);
      return startRow > endRow || startCol > endCol
        ? []
        : [{ endCol, endRow, startCol, startRow }];
    });
    const selectedCellCount = boundedRanges.reduce(
      (total, range) => total
        + ((range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)),
      0,
    );
    const samples: StatusBarCellSample[] = [];
    const includeValue = (value: CellValue, displayFormat: string | undefined) => {
      samples.push({value: materializeFormulaResult(value), displayFormat});
    };

    if (selectedCellCount <= MAX_DENSE_STATUS_SCAN_CELLS) {
      const visited = new Set<string>();
      for (const range of boundedRanges) {
        for (let row = range.startRow; row <= range.endRow; row += 1) {
          for (let col = range.startCol; col <= range.endCol; col += 1) {
            const key = `${row}:${col}`;
            if (visited.has(key)) continue;
            visited.add(key);
            const cell = this.context.engine.getCellData(state.activeSheetId, row, col);
            if (cell) includeValue(cell.value, cell.format?.displayFormat);
          }
        }
      }
    } else {
      let inspectedCellCount = 0;
      for (const key in sheet.cells) {
        inspectedCellCount += 1;
        if (inspectedCellCount > MAX_SPARSE_STATUS_SCAN_CELLS) {
          return { limitReached: true, mode, selection: null };
        }
        const cell = sheet.cells[key]!;
        const coord = parseKey(key);
        const selected = boundedRanges.some((range) => (
          coord.row >= range.startRow
          && coord.row <= range.endRow
          && coord.col >= range.startCol
          && coord.col <= range.endCol
        ));
        if (selected) includeValue(cell.value, cell.format?.displayFormat);
      }
    }

    return {mode, selection: summarizeStatusBarCells(samples)};
  }
}
