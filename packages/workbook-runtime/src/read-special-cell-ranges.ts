import { isError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type { CellRange, DataValidationRule } from "@msheet/core/types";
import { storedCellsInRange, type CellStore } from "./internal/cell-store";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateCell } from "./features/candidate-cell";
import type { CalculationBudget } from "./model/calculation-limits";

export type WorkbookSpecialCellKind = "blanks" | "constants" | "formulas" | "errors" | "dataValidation";
export type WorkbookSpecialCellValueType = "numbers" | "text" | "logicals" | "errors";
export interface WorkbookSpecialCellOptions {readonly valueTypes?: readonly WorkbookSpecialCellValueType[]}

/** Sparse content classification and blank complement. Formula inputs count as
 * content even when their result is empty; spill children remain formulas. */
export function readSpecialCellRanges(source: Parameters<typeof readCandidateCell>[0],
  rules: readonly Immutable<DataValidationRule>[], ranges: readonly Immutable<CellRange>[],
  kind: WorkbookSpecialCellKind, options: WorkbookSpecialCellOptions | undefined, budget: CalculationBudget,
  grid: {readonly rows: number; readonly cols: number}): readonly Immutable<CellRange>[] {
  if (!["blanks", "constants", "formulas", "errors", "dataValidation"].includes(kind)) throw new TypeError("Unknown special cell kind.");
  if (Array.isArray(options?.valueTypes)) budget.charge("maxExpressionSteps", options.valueTypes.length);
  if (options?.valueTypes !== undefined && (!Array.isArray(options.valueTypes)
    || options.valueTypes.some(type => !["numbers", "text", "logicals", "errors"].includes(type)))) throw new TypeError("Unknown special cell value type.");
  const result: CellRange[] = [], step = () => budget.charge("maxExpressionSteps", 1);
  const push = (top: number, left: number, bottom: number, right: number) => {
    if (top > bottom || left > right) return;
    budget.charge("maxMaterializedCells", 1);
    result.push({start: {row: top, col: left}, end: {row: bottom, col: right}});
  };
  const layers: CellStore<unknown>[] = [source.cells, source.calculated, source.generated?.cells ?? null];
  for (const range of ranges) {
    step();
    const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
    const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
    if (kind === "dataValidation") {
      for (const rule of rules) {step(); for (const area of rule.ranges) {
        step(); push(Math.max(top, Math.min(area.start.row, area.end.row)), Math.max(left, Math.min(area.start.col, area.end.col)),
          Math.min(bottom, grid.rows - 1, Math.max(area.start.row, area.end.row)), Math.min(right, grid.cols - 1, Math.max(area.start.col, area.end.col)));
      }}
      continue;
    }
    const visited = new Set<string>(), occupied = new Map<number, number[]>();
    for (const layer of layers) for (const [row, col] of storedCellsInRange(layer, top, left, bottom, right, step)) {
      step(); const key = `${row}:${col}`; if (visited.has(key)) continue;
      budget.charge("maxMaterializedCells", 1); visited.add(key);
      const cell = readCandidateCell(source, row, col, budget);
      if (cell) budget.charge("maxExpressionSteps", cell.input.length);
      const hasContent = !!cell && (cell.input.trim() !== "" || cell.value !== null);
      if (kind === "blanks") {
        if (hasContent) {
          budget.charge("maxMaterializedCells", 1);
          const cols = occupied.get(row) ?? []; cols.push(col); occupied.set(row, cols);
        }
        continue;
      }
      if (!cell) continue;
      if (options?.valueTypes) budget.charge("maxExpressionSteps", options.valueTypes.length);
      const value = cell.value;
      const valueType = isError(value) ? "errors" : typeof value === "boolean" ? "logicals"
        : typeof value === "string" ? "text" : isNumericValue(value) ? "numbers"
        : cell.source?.kind === "number" || cell.source?.kind === "temporal" ? "numbers"
        : cell.source?.kind === "text" ? "text" : cell.source?.kind === "boolean" ? "logicals" : null;
      if (kind === "errors" ? isError(value)
        : (!options?.valueTypes || valueType !== null && options.valueTypes.includes(valueType))
          && (kind === "formulas" ? cell.source?.kind === "formula"
            : hasContent && cell.source?.kind !== "formula" && cell.spill?.kind !== "child")) push(row, col, row, col);
    }
    if (kind === "blanks") {
      const rows = [...occupied.keys()].sort((a, b) => {step(); return a - b;});
      let nextRow = top;
      for (const row of rows) {
        step(); push(nextRow, left, row - 1, right);
        const columns = occupied.get(row)!.sort((a, b) => {step(); return a - b;});
        let nextCol = left;
        for (const col of columns) {step(); push(row, nextCol, row, col - 1); nextCol = col + 1;}
        push(row, nextCol, row, right); nextRow = row + 1;
      }
      push(nextRow, left, bottom, right);
    }
  }
  return ownData(coalesceSelectionRanges(result, {charge(units) {
    budget.charge("maxExpressionSteps", units); budget.charge("maxMaterializedCells", units);
  }}));
}
