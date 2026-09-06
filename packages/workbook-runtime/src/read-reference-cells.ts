import { readDocumentRecord as record } from "./model/document-record";
import { ownData, type Immutable } from "./internal/owned-data";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "./model/calculation-limits";
import type { WorkbookCellSnapshot, WorkbookReferenceArea, WorkbookReferenceCells } from "./model/reference-read";
export type { WorkbookReferenceArea, WorkbookReferenceCells } from "./model/reference-read";

/** Capture and preflight every requested area before any content reads. Area
 * order/repetition are meaningful; boundaries and blank positions are retained. */
export function readReferenceCells(input: readonly WorkbookReferenceArea[], limits: CalculationLimits, budget: CalculationBudget,
  ports: {sheetSize(id: string): {readonly rows: number; readonly cols: number} | undefined;
    /** The root cell reader charges this same budget for content traversal. */
    readCell(id: string, row: number, col: number): WorkbookCellSnapshot | undefined}): readonly Immutable<WorkbookReferenceCells>[] {
  if (!Array.isArray(input) || Object.getPrototypeOf(input) !== Array.prototype) throw new TypeError("Expected reference areas.");
  budget.charge("maxMaterializedCells", input.length);
  for (const key of Reflect.ownKeys(input)) if (key !== "length" && (typeof key !== "string" || !/^(0|[1-9][0-9]*)$/.test(key) || Number(key) >= input.length))
    throw new TypeError("Invalid reference area array field.");
  const plan = [];
  let remaining = limits.maxArrayCells, remainingReads = budget.remaining("maxCellReads");
  for (let index = 0; index < input.length; index++) {
    const entry = Object.getOwnPropertyDescriptor(input, String(index));
    if (!entry || !("value" in entry)) throw new TypeError("Invalid reference area entry.");
    const area = record(entry.value, ["sheetId", "range"]), range = record(area.range, ["start", "end"]);
    if (typeof area.sheetId !== "string") throw new TypeError("Invalid reference worksheet.");
    budget.charge("maxExpressionSteps", area.sheetId.length);
    const size = ports.sheetSize(area.sheetId);
    if (!size) throw new RangeError("Reference worksheet does not exist.");
    const point = (input: unknown) => {
      const point = record(input, ["row", "col"]);
      if (typeof point.row !== "number" || typeof point.col !== "number" || ![point.row, point.col].every(n => Number.isSafeInteger(n) && n >= 0)
        || point.row >= size.rows || point.col >= size.cols) throw new RangeError("Reference area is outside its worksheet.");
      return {row: point.row, col: point.col};
    };
    const a = point(range.start), b = point(range.end);
    const start = {row: Math.min(a.row, b.row), col: Math.min(a.col, b.col)}, end = {row: Math.max(a.row, b.row), col: Math.max(a.col, b.col)};
    const height = end.row - start.row + 1, width = end.col - start.col + 1;
    if (height > remaining / width) throw new CalculationLimitError("maxArrayCells");
    if (height > remainingReads / width) throw new CalculationLimitError("maxCellReads");
    remaining -= height * width; remainingReads -= height * width;
    budget.charge("maxMaterializedCells", height * width);
    plan.push({sheetId: area.sheetId, range: {start, end}});
  }
  return ownData(plan.map(area => {
    const cells = [];
    for (let row = area.range.start.row; row <= area.range.end.row; row++) for (let col = area.range.start.col; col <= area.range.end.col; col++)
      cells.push({row, col, cell: ports.readCell(area.sheetId, row, col) ?? null});
    return {...area, cells};
  }));
}
