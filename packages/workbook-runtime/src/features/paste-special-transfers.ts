import type {CellCoord, CellRange} from "@msheet/core/types";
import {readStoredCell} from "../internal/cell-store";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";
import type {StoredValue} from "../model/value";
import type {CapturedRangeCopySource} from "../range-copy-source";
import {isPasteSpecialRange, preparePasteSpecialSourceGeometry} from "./paste-special-geometry";
export interface PasteSpecialTransfer {
  readonly source: CapturedRangeCopySource;
  readonly range: Immutable<CellRange>;
  readonly targetStart: Readonly<CellCoord>;
}
/** Translation-only units preserve historical formula programs even when the
 * overall operation transposes cells. Ordinary rectangular copies stay compact. */
export function preparePasteSpecialTransfers(sources: readonly CapturedRangeCopySource[], target: Immutable<CellRange>,
  options: {readonly transpose: boolean; readonly skipBlanks: boolean}, budget: CalculationBudget) {
  if (!isPasteSpecialRange(target)) throw new TypeError("Invalid Paste Special destination.");
  const {firstRow, firstCol, lastRow, lastCol} = preparePasteSpecialSourceGeometry(sources, budget);
  const rows = options.transpose ? lastCol - firstCol + 1 : lastRow - firstRow + 1;
  const cols = options.transpose ? lastRow - firstRow + 1 : lastCol - firstCol + 1;
  if ((target.end.row - target.start.row + 1) % rows || (target.end.col - target.start.col + 1) % cols)
    throw new TypeError("Paste Special destination must contain complete source tiles.");
  for (const source of sources) if (options.skipBlanks && source.values === undefined) throw new TypeError("Paste Special requires copy-time source values.");
  const transfers: PasteSpecialTransfer[] = [];
  for (let tileRow = target.start.row; tileRow <= target.end.row; tileRow += rows) {
    for (let tileCol = target.start.col; tileCol <= target.end.col; tileCol += cols) {
      for (const source of sources) {
        budget.charge("maxExpressionSteps", 1);
        const to = (row: number, col: number) => ({row: tileRow + (options.transpose ? col - firstCol : row - firstRow),
          col: tileCol + (options.transpose ? row - firstRow : col - firstCol)});
        if (!options.transpose && !options.skipBlanks) {
          budget.charge("maxMaterializedCells", 1);
          transfers.push({source, range: source.range, targetStart: to(source.range.start.row, source.range.start.col)});
          continue;
        }
        for (let row = source.range.start.row; row <= source.range.end.row; row++) {
          for (let col = source.range.start.col; col <= source.range.end.col; col++) {
            budget.charge("maxCellReads", 1);
            if (options.skipBlanks) {
              budget.charge("maxCellReads", 2);
              const entry = readStoredCell<AuthoredCell>(source.sheet.cells, row, col), cell = entry.present ? entry.value : undefined;
              const value = readStoredCell<StoredValue>(source.values!, row, col);
              if ((!cell || cell.content.kind === "literal" && cell.content.input === "") && (!value.present || value.value === null)) continue;
            }
            budget.charge("maxMaterializedCells", 1);
            transfers.push({source, range: {start: {row, col}, end: {row, col}}, targetStart: to(row, col)});
          }
        }
      }
    }
  }
  return transfers;
}
