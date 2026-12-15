import {prepareGridGrowth} from "./features/grid-growth";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import type {Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

/** Detached growth shared by explicit growth and whole-axis insertion. Grow
 * caller bindings before structural projection; defaults retain their high-water mark. */
export function growSheetGridState(base: Immutable<WorkbookState>, target: string | undefined,
  requested: {readonly rows: number; readonly cols: number}, budget: CalculationBudget): Immutable<WorkbookState> {
  const document = base.document;
  const growth = prepareGridGrowth(document.sheets, document.defaultGrid, target, requested, budget);
  if (!growth) return base;
  const sheets = {...document.sheets};
  for (const [id, dimensions] of Object.entries(growth.grids)) sheets[id] = {...sheets[id], ...dimensions};
  const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
  return {...base, document: {...document, sheets, namedRanges, defaultGrid: growth.defaultGrid}};
}
