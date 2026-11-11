import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredSheet} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import type {WorkbookAutomaticRowHeight} from "../row-height-resolver";
import {copyAxisMap} from "./copy-axis-map";

type Maps = Partial<Pick<AuthoredSheet, "columnWidths" | "rowHeights" | "hiddenRows" | "hiddenColumns">>;
type Axis = "rows" | "columns" | "sheet";

/** Captures use absolute worksheet indices. Automatic expansions are layout
 * results: only the row's authored base size participates in a transfer. */
export function captureAxisMetadata(source: Maps, axis: Axis | undefined, bounds: RectBounds,
  automaticRows: readonly WorkbookAutomaticRowHeight[], sheetId: string, budget: CalculationBudget): Maps {
  const clip = <T>(map: Readonly<Record<number, T>>, first: number, last: number) => {
    const result: Record<number, T> = {};
    for (const [key, value] of Object.entries(map)) {
      budget.charge("maxCellReads", 1);
      const index = Number(key);
      if (index >= first && index <= last) {budget.charge("maxMaterializedCells", 1); result[index] = value;}
    }
    return result;
  };
  const columnWidths = clip(source.columnWidths ?? {}, bounds.topLeft.col, bounds.bottomRight.col);
  const result: Maps = {columnWidths};
  if (axis === "columns" || axis === "sheet") result.hiddenColumns = clip(source.hiddenColumns ?? {}, bounds.topLeft.col, bounds.bottomRight.col);
  if (axis === "rows" || axis === "sheet") {
    const rowHeights = clip(source.rowHeights ?? {}, bounds.topLeft.row, bounds.bottomRight.row);
    for (const row of automaticRows) {
      budget.charge("maxCellReads", 1);
      if (row.sheetId === sheetId && row.row >= bounds.topLeft.row && row.row <= bounds.bottomRight.row && source.rowHeights?.[row.row] === row.size) {
        if (row.baseSize === null) delete rowHeights[row.row];
        else rowHeights[row.row] = row.baseSize;
      }
    }
    result.rowHeights = rowHeights;
    result.hiddenRows = clip(source.hiddenRows ?? {}, bounds.topLeft.row, bounds.bottomRight.row);
  }
  return result;
}

/** Only the selected axis participates; sheet paste resets the entire grown
 * destination, including overrides beyond the captured source grid. */
export function prepareWholeAxisMetadata(source: Maps, target: Maps, axis: Axis, bounds: RectBounds,
  start: {row: number; col: number}, grid: {rows: number; cols: number}, budget: CalculationBudget): Maps {
  const result: Maps = {};
  const transfer = (vertical: boolean) => {
    const count = vertical ? grid.rows : grid.cols;
    const first = axis === "sheet" ? 0 : vertical ? bounds.topLeft.row : bounds.topLeft.col;
    const last = axis === "sheet" ? count - 1 : vertical ? bounds.bottomRight.row : bounds.bottomRight.col;
    const to = vertical ? start.row : start.col;
    const sizeField = vertical ? "rowHeights" : "columnWidths", hiddenField = vertical ? "hiddenRows" : "hiddenColumns";
    const dimension = vertical ? "row" : "column";
    result[sizeField] = copyAxisMap(source[sizeField] ?? {}, target[sizeField] ?? {}, count, first, last, to, dimension, "dimension", budget);
    const hidden = copyAxisMap(source[hiddenField] ?? {}, target[hiddenField] ?? {}, count, first, last, to, dimension, "visibility", budget);
    if (target[hiddenField] !== undefined || Object.keys(hidden).length) result[hiddenField] = hidden;
  };
  if (axis !== "columns") transfer(true);
  if (axis !== "rows") transfer(false);
  return result;
}
