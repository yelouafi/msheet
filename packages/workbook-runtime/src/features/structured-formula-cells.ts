import {getStructuredReferenceOccurrences} from "@msheet/formula-language";
import type {CellCoord} from "@msheet/core/types";
import {storedCells, type CellStore} from "../internal/cell-store";
import {ownData, type Immutable} from "../internal/owned-data";
import type {AuthoredCell} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";

// Cell-store roots are immutable. History may retain an old root, so cache by
// its identity rather than by worksheet ID or the latest workbook revision.
const indexes = new WeakMap<object, readonly Immutable<CellCoord>[]>();
const empty: readonly Immutable<CellCoord>[] = Object.freeze([]);

/** Candidates for structured-reference invalidation, in authored coordinates. */
export function structuredFormulaCells(cells: CellStore<AuthoredCell>, budget?: CalculationBudget): readonly Immutable<CellCoord>[] {
  if (cells === null) return empty;
  const cached = indexes.get(cells);
  if (cached) return cached;
  const coordinates: CellCoord[] = [];
  for (const [row, col, cell] of storedCells<AuthoredCell>(cells)) {
    budget?.charge("maxCellReads", 1);
    if (cell.content.kind !== "formula") continue;
    const formula = cell.content.formula;
    budget?.charge("maxExpressionSteps", formula.length);
    if (!formula.includes("[") || !getStructuredReferenceOccurrences(formula).length) continue;
    budget?.charge("maxMaterializedCells", 1);
    coordinates.push({row, col});
  }
  const index = ownData(coordinates);
  indexes.set(cells, index);
  return index;
}
