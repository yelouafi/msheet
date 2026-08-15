import { normalizeBounds } from "@msheet/core/bounds";
import { parseKey } from "@msheet/core/cell-address";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import type { CellValue, SelectionState } from "@msheet/core/types";
import { materializeFormulaResult } from "@msheet/formula/reference-value";
import type { SpreadsheetEngine } from "@msheet/workbook";

const MAX_DENSE_STATUS_SCAN_CELLS = 10_000;
const MAX_SPARSE_STATUS_SCAN_CELLS = 10_000;
const MAX_STATUS_SELECTION_RANGES = 128;

export interface SpreadsheetStatusBarSelectionReadModel {
  average: number | null;
  countNonBlank: number;
  countNumbers: number;
  /** Shared workbook display format for numeric source cells, when unambiguous. */
  displayFormat?: string;
  maximum: number | null;
  minimum: number | null;
  sum: number | null;
}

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
    let countNonBlank = 0;
    let countNumbers = 0;
    let maximum: number | null = null;
    let minimum: number | null = null;
    let sum = 0;
    let commonDisplayFormat: string | undefined;
    let hasNumericDisplayFormat = false;
    let hasMixedNumericDisplayFormats = false;
    const includeValue = (rawValue: CellValue, displayFormat: string | undefined) => {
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
      if (countNumbers === 1) {
        commonDisplayFormat = displayFormat;
        hasNumericDisplayFormat = displayFormat !== undefined;
      } else if (displayFormat !== commonDisplayFormat) {
        hasMixedNumericDisplayFormats = true;
      }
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

    if (countNonBlank === 0) return { mode, selection: null };
    return {
      mode,
      selection: {
        average: countNumbers > 0 ? sum / countNumbers : null,
        countNonBlank,
        countNumbers,
        ...(hasNumericDisplayFormat && !hasMixedNumericDisplayFormats
          ? { displayFormat: commonDisplayFormat }
          : {}),
        maximum,
        minimum,
        sum: countNumbers > 0 ? sum : null,
      },
    };
  }
}
