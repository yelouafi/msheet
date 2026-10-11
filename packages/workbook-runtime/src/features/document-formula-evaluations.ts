import { readStoredCell, storedCells, type CellStore } from "../internal/cell-store";
import type { AuthoredCell, FormulaEvaluationInput } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeFormulaEvaluationInput } from "../model/document-evaluation";
import { prepareDocumentCellRecords } from "./document-cell-records";

/** Every authored formula owns one evaluation input, including error formulas;
 * literals, spill children and generated cells never own such records. */
export function decodeDocumentFormulaEvaluations(input: unknown,
  authored: CellStore<AuthoredCell>, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  const records = prepareDocumentCellRecords<FormulaEvaluationInput>(input, grid, decodeFormulaEvaluationInput, budget);
  for (const [row, col] of storedCells(records)) {
    budget.charge("maxCellReads", 1);
    const cell = readStoredCell(authored, row, col);
    if (!cell.present || cell.value.content.kind !== "formula") throw new TypeError("Orphaned formula evaluation input.");
  }
  for (const [row, col, cell] of storedCells(authored)) {
    budget.charge("maxCellReads", 1);
    if (cell.content.kind === "formula" && !readStoredCell(records, row, col).present) throw new TypeError("Missing formula evaluation input.");
  }
  return records;
}
