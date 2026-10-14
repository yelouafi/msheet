import {hasStoredCell, readUnobservedStoredCell, unobservedStoredCells, storedCellCoordinatesInRange, type CellStore} from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import type { CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

export interface CellAgreement {
  /** Distinct addresses whose saved and recomputed records differ. */
  readonly changed: number;
  /** The first `sampleLimit` differing addresses, row-major. */
  readonly samples: readonly {readonly row: number; readonly col: number}[];
}

/** Count (never throw on) the differences between saved and recomputed logical
 * results; internal tree topology is not compared. Every recomputed record the
 * file lacks is a difference, literal caches included: saving writes them, so a
 * file without one is not a fixed point of load and save. Saved records and
 * recomputed-only records are disjoint address sets, so no address counts
 * twice. */
export function compareDocumentResultAgreement(
  saved: CellStore<CalculatedCell>, rebuilt: CellStore<CalculatedCell>, budget: CalculationBudget, sampleLimit: number): CellAgreement {
  let changed = 0;
  const samples: {row: number; col: number}[] = [];
  const note = (row: number, col: number) => {
    changed++;
    if (samples.length === sampleLimit && !(samples[sampleLimit - 1].row > row || samples[sampleLimit - 1].row === row && samples[sampleLimit - 1].col > col)) return;
    let at = samples.length;
    while (at > 0 && (samples[at - 1].row > row || samples[at - 1].row === row && samples[at - 1].col > col)) at--;
    samples.splice(at, 0, {row, col});
    if (samples.length > sampleLimit) samples.pop();
  };
  for (const [row, col, value] of unobservedStoredCells<CalculatedCell>(saved)) {
    budget.charge("maxCellReads", 2);
    const expected = readUnobservedStoredCell(rebuilt, row, col);
    if (!expected.present || !equalData(value, expected.value)) note(row, col);
  }
  for (const [row, col] of storedCellCoordinatesInRange(rebuilt, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
    budget.charge("maxCellReads", 3);
    if (!hasStoredCell(saved, row, col)) note(row, col);
  }
  return {changed, samples};
}

/** Rows whose filter visibility differs (absent means visible). */
export function countChangedFilterRows(saved: Readonly<Record<number, boolean>> | undefined,
  rebuilt: Readonly<Record<number, boolean>> | undefined, budget: CalculationBudget): number {
  if (saved === rebuilt) return 0;
  let changed = 0;
  const savedRows = Object.keys(saved ?? {}), rebuiltRows = Object.keys(rebuilt ?? {});
  budget.charge("maxCellReads", savedRows.length + rebuiltRows.length);
  for (const row of savedRows) if (Boolean(saved![Number(row)]) !== Boolean(rebuilt?.[Number(row)])) changed++;
  for (const row of rebuiltRows) if (!Object.hasOwn(saved ?? {}, row) && rebuilt![Number(row)]) changed++;
  return changed;
}
