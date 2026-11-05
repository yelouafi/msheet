import {UniformCellCodec} from "../internal/uniform-cell-codec";
import type {Immutable} from "../internal/owned-data";
import { hasStoredCell, readStoredCellFields, storedCellFieldsInRange, type CellStore } from "../internal/cell-store";
import type { AuthoredCell, FormulaEvaluationInput } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeFormulaEvaluationInput } from "../model/document-evaluation";
import { planDocumentCellRecords } from "./document-cell-records";

/** Every authored formula owns one evaluation input, including error formulas;
 * literals, spill children and generated cells never own such records. */
export function* planDocumentFormulaEvaluations(input: unknown,
  authored: CellStore<AuthoredCell>, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  const stamps = new Map<string, Immutable<FormulaEvaluationInput>>();
  let records: CellStore<FormulaEvaluationInput>;
  try {
    records = yield* planDocumentCellRecords<FormulaEvaluationInput>(input, grid, value => {
      const decoded = decodeFormulaEvaluationInput(value);
      const key = `${Object.is(decoded.time, -0) ? "-0" : decoded.time}:${decoded.timeZoneOffsetMinutes}:${Object.is(decoded.randomSeed, -0) ? "-0" : decoded.randomSeed}`;
      const previous = stamps.get(key); if (previous) return previous;
      if (stamps.size === 128) stamps.delete(stamps.keys().next().value!);
      stamps.set(key, decoded); return decoded;
    }, budget, new UniformCellCodec<FormulaEvaluationInput>());
  } finally {stamps.clear();}
  let work = 0;
  for (const [row, col] of storedCellFieldsInRange(records, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
    if (++work % 1024 === 0) yield;
    budget.charge("maxCellReads", 1);
    const cell = readStoredCellFields(authored, row, col);
    if (cell?.(["content", "kind"]) !== "formula") throw new TypeError("Orphaned formula evaluation input.");
  }
  for (const [row, col, read] of storedCellFieldsInRange(authored, 0, 0, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER)) {
    if (++work % 1024 === 0) yield;
    budget.charge("maxCellReads", 1);
    if (read(["content", "kind"]) === "formula" && !hasStoredCell(records, row, col)) throw new TypeError("Missing formula evaluation input.");
  }
  return records;
}

export function decodeDocumentFormulaEvaluations(...args: Parameters<typeof planDocumentFormulaEvaluations>) {
  const plan = planDocumentFormulaEvaluations(...args);
  let step = plan.next(); while (!step.done) step = plan.next();
  return step.value;
}
