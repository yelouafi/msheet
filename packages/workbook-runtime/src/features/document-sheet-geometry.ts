import {validateDocumentMergeOverlap} from "./document-merge-overlap";
import type { MergeRegion } from "@msheet/core/types";
import { cellKey } from "@msheet/core/cell-address";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";

function entries(input: unknown, budget: CalculationBudget): [string, unknown][] {
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Expected a plain document geometry map.");
  const fields = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(fields);
  budget.charge("maxMaterializedCells", keys.length);
  return keys.map(key => {
    if (typeof key !== "string" || !("value" in fields[key])) throw new TypeError("Invalid document geometry field.");
    return [key, fields[key].value];
  });
}

/** Preserve format-neutral imported dimensions, including zero-size overrides;
 * UI resizing minimums belong to the resize command, not document decoding. */
export function decodeDocumentAxisMap(input: unknown, count: number, kind: "dimension", budget: CalculationBudget): Readonly<Record<number, number>>;
export function decodeDocumentAxisMap(input: unknown, count: number, kind: "visibility", budget: CalculationBudget): Readonly<Record<number, boolean>>;
export function decodeDocumentAxisMap(input: unknown, count: number, kind: "dimension" | "visibility", budget: CalculationBudget) {
  if (!Number.isSafeInteger(count) || count < 1) throw new TypeError("Invalid document axis size.");
  if (kind !== "dimension" && kind !== "visibility") throw new TypeError("Invalid document axis map kind.");
  const result: Record<number, number | boolean> = Object.create(null);
  for (const [key, value] of entries(input, budget)) {
    const index = Number(key);
    if (!Number.isSafeInteger(index) || index < 0 || index >= count || String(index) !== key) throw new TypeError("Invalid document axis index.");
    if (kind === "dimension" ? typeof value !== "number" || !Number.isFinite(value) || value < 0 || value > Number.MAX_SAFE_INTEGER : typeof value !== "boolean") {
      throw new TypeError("Invalid document axis value.");
    }
    result[index] = value as number | boolean;
  }
  return ownData(result);
}

/** Validate canonical merge ownership without visiting every covered cell.
 * Large catalogs use an indexed sweep; tiny catalogs avoid index allocation. */
export function decodeDocumentMerges(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid document merge grid.");
  const result: Record<string, MergeRegion> = Object.create(null);
  const ranges: MergeRegion[] = [];
  for (const [key, value] of entries(input, budget)) {
    const range = readDocumentRecord(value, ["start", "end"]);
    function coord(value: unknown) {
      const point = readDocumentRecord(value, ["row", "col"]);
      if (![point.row, point.col].every(value => typeof value === "number" && Number.isSafeInteger(value) && value >= 0)
        || (point.row as number) >= grid.rows || (point.col as number) >= grid.cols) throw new TypeError("Invalid document merge coordinate.");
      return {row: point.row as number, col: point.col as number};
    }
    const start = coord(range.start), end = coord(range.end);
    if (start.row > end.row || start.col > end.col || key !== cellKey(start.row, start.col)
      || start.row === end.row && start.col === end.col) throw new TypeError("Document merges require canonical nontrivial rectangles.");
    const merge = {start, end}; result[key] = merge; ranges.push(merge);
  }
  if (ranges.length > 32) {
    validateDocumentMergeOverlap(ranges, budget);
    return ownData(result);
  }
  ranges.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.start.row - b.start.row || a.start.col - b.start.col;});
  const active: MergeRegion[] = [];
  for (const range of ranges) {
    let retained = 0;
    for (const previous of active) {
      budget.charge("maxDependencyEdges", 1);
      if (previous.end.row < range.start.row) continue;
      if (previous.start.col <= range.end.col && range.start.col <= previous.end.col) throw new TypeError("Document merge rectangles overlap.");
      active[retained++] = previous;
    }
    active.length = retained;
    active.push(range);
  }
  return ownData(result);
}
