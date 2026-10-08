import type { WorkbookState } from "./model/workbook";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type { CellShift } from "./internal/cell-shift";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import { prepareCellShiftGeneratedOwners } from "./features/cell-shift-generated-owners";
import { prepareCellShiftPivotSchemas } from "./prepare-cell-shift-pivot-schemas";
import { prepareCellShiftWorkbookTables } from "./prepare-cell-shift-workbook-tables";
import { prepareCellShiftPivotSources } from "./prepare-cell-shift-pivot-sources";

/** Private composition. Captured schemas and generated ownership use the
 * original settled version; calculation and remaining reference owners must
 * still settle before command publication. */
export function prepareCellShiftWorkbookPivots(state: Immutable<WorkbookState>, sheetId: string,
  shift: CellShift, nextTableColumn: number, nextPivotField: number, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const pivotTables = prepareCellShiftGeneratedOwners({spills: state.calculation.spillAnchors[sheetId] ?? null,
    pivots: state.document.pivotTables, results: state.calculation.pivots}, sheetId, shift, budget);
  const schemas = prepareCellShiftPivotSchemas(state, sheetId, shift, budget);
  const tables = prepareCellShiftWorkbookTables(schemas, sheetId, shift, nextTableColumn, budget, registry);
  const sources = prepareCellShiftPivotSources({sources: tables.document.pivotSources, pivots: pivotTables, objects: tables.document.sheetObjects},
    sheetId, shift, nextPivotField, budget);
  return {...tables, document: ownData({...tables.document, pivotTables, pivotSources: sources.sources}), nextPivotField: sources.nextPivotField};
}
