import { readStoredCell, storedCells, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";

/** Compare logical results, never internal tree topology. Literal caches are
 * optional because their value already belongs to authored data; formula and
 * spill results require complete agreement with independent reconstruction. */
export function validateDocumentResultAgreement(authored: CellStore<AuthoredCell>,
  saved: CellStore<CalculatedCell>, rebuilt: CellStore<CalculatedCell>, budget: CalculationBudget) {
  for (const [row, col, value] of storedCells<CalculatedCell>(saved)) {
    budget.charge("maxCellReads", 2);
    const expected = readStoredCell(rebuilt, row, col);
    if (!expected.present || !equalData(value, expected.value)) throw new TypeError("Saved cell result disagrees with reconstructed calculation.");
  }
  for (const [row, col, value] of storedCells<CalculatedCell>(rebuilt)) {
    budget.charge("maxCellReads", 3);
    const original = readStoredCell(authored, row, col);
    if ((value.spill || original.present && original.value.content.kind === "formula") && !readStoredCell(saved, row, col).present) {
      throw new TypeError("Saved calculation is missing a formula or spill result.");
    }
  }
}
