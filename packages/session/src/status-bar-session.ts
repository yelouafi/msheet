import { normalizeBounds } from "@msheet/core/bounds";
import { parseKey } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue, SelectionState } from "@msheet/core/types";
import { materializeFormulaResult } from "@msheet/formula/reference-value";
import type { SpreadsheetEngine } from "@msheet/workbook";

const MAX_DENSE_STATUS_SCAN_CELLS = 10_000;

export interface SpreadsheetStatusBarSelectionReadModel {
  average: number | null;
  countNonBlank: number;
  countNumbers: number;
  maximum: number | null;
  minimum: number | null;
  sum: number | null;
}

export interface SpreadsheetStatusBarReadModel {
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
    const usedRange = this.context.engine.getUsedRange(state.activeSheetId);
    const mode = state.editingCell ? "edit" : "ready";
    if (!usedRange) return { mode, selection: null };

    const boundedRanges = state.selection.ranges.flatMap((range) => {
      const bounds = normalizeBounds(range);
      const startRow = Math.max(bounds.topLeft.row, usedRange.topLeft.row);
      const endRow = Math.min(bounds.bottomRight.row, usedRange.bottomRight.row);
      const startCol = Math.max(bounds.topLeft.col, usedRange.topLeft.col);
      const endCol = Math.min(bounds.bottomRight.col, usedRange.bottomRight.col);
      return startRow > endRow || startCol > endCol
        ? []
        : [{ endCol, endRow, startCol, startRow }];
    });
    const selectedCellCount = boundedRanges.reduce(
      (total, range) => total
        + ((range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)),
      0,
    );
    let countNonBlank = 0;
    let countNumbers = 0;
    let maximum: number | null = null;
    let minimum: number | null = null;
    let sum = 0;
    const includeValue = (rawValue: CellValue) => {
      if (rawValue === null) return;
      const value = materializeFormulaResult(rawValue);
      if (value === null) return;
      countNonBlank += 1;
      if (!isNumericValue(value)) return;
      const number = numericToApproxNumber(value);
      countNumbers += 1;
      sum += number;
      minimum = minimum === null ? number : Math.min(minimum, number);
      maximum = maximum === null ? number : Math.max(maximum, number);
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
            if (cell) includeValue(cell.value);
          }
        }
      }
    } else {
      const sheet = this.context.engine.getState().sheets[state.activeSheetId];
      for (const [key, cell] of Object.entries(sheet?.cells ?? {})) {
        const coord = parseKey(key);
        const selected = boundedRanges.some((range) => (
          coord.row >= range.startRow
          && coord.row <= range.endRow
          && coord.col >= range.startCol
          && coord.col <= range.endCol
        ));
        if (selected) includeValue(cell.value);
      }
    }

    if (countNonBlank === 0) return { mode, selection: null };
    return {
      mode,
      selection: {
        average: countNumbers > 0 ? sum / countNumbers : null,
        countNonBlank,
        countNumbers,
        maximum,
        minimum,
        sum: countNumbers > 0 ? sum : null,
      },
    };
  }
}
