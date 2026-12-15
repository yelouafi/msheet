import type { CellRange, DataValidationListSource } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { ValidationSourceError } from "./data-validation-check";

export type ValidationListRange = {readonly sheetId: string; readonly range: Immutable<CellRange>};
export interface ValidationListQueries {
  resolveReference?(formula: string): ReturnType<ValidationListQueries["resolveName"]>;
  resolveName(name: string): ValidationListRange | {readonly areas: readonly ValidationListRange[]} | {readonly error: ValidationSourceError};
  sheetSize(sheetId: string): {readonly rows: number; readonly cols: number} | undefined;
  readDisplayValue(sheetId: string, row: number, col: number): string;
}

/** Materialize from a single captured candidate. Reserve the clipped traversal
 * before reading cells, including blank and duplicate source values. */
export function resolveValidationList(source: Immutable<DataValidationListSource>, locale: string,
  queries: ValidationListQueries, budget: CalculationBudget) {
  const values: string[] = [], seen = new Set<string>();
  const add = (input: string) => {
    budget.charge("maxCellReads", input.length + 1);
    const text = input.trim(), key = text.toLocaleLowerCase(locale);
    if (text && !seen.has(key)) {seen.add(key); values.push(text);}
  };
  const failed = (error: ValidationSourceError) => ownData({values: [] as string[], error});
  if (source.kind === "literal") {
    budget.charge("maxMaterializedCells", source.values.length);
    for (const value of source.values) add(value);
  } else {
    budget.charge("maxDependencyEdges", 1);
    const target = source.kind === "reference" ? queries.resolveReference?.(source.formula) ?? {error: "unresolved" as const} : queries.resolveName(source.name);
    if ("error" in target) return failed(target.error);
    const areas = "areas" in target ? target.areas : [target];
    budget.charge("maxMaterializedCells", areas.length);
    const prepared = [];
    for (const area of areas) {
      budget.charge("maxDependencyEdges", 1);
      const size = queries.sheetSize(area.sheetId);
      if (!size) return failed("missingSheet");
      const {start, end} = area.range;
      if (![start.row, end.row, start.col, end.col].every(value => Number.isSafeInteger(value) && value >= 0)) return failed("invalidRange");
      const top = Math.min(start.row, end.row), bottom = Math.min(Math.max(start.row, end.row), size.rows - 1);
      const left = Math.min(start.col, end.col), right = Math.min(Math.max(start.col, end.col), size.cols - 1);
      if (top > bottom || left > right) continue;
      const height = bottom - top + 1, width = right - left + 1;
      // Reserve the complete source before any display reads. Later invalid or
      // oversized areas cannot leak a partially materialized list.
      if (height > budget.remaining("maxMaterializedCells") / width) {
        budget.charge("maxMaterializedCells", budget.remaining("maxMaterializedCells"));
        budget.charge("maxMaterializedCells", 1);
      }
      budget.charge("maxMaterializedCells", height * width);
      prepared.push({sheetId: area.sheetId, top, bottom, left, right});
    }
    for (const area of prepared) for (let row = area.top; row <= area.bottom; row++) for (let col = area.left; col <= area.right; col++) {
      budget.charge("maxCellReads", 1);
      add(queries.readDisplayValue(area.sheetId, row, col));
    }
  }
  return values.length ? ownData({values}) : failed("empty");
}
