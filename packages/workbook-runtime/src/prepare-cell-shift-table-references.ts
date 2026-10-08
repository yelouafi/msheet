import type { AuthoredWorkbook } from "./model/workbook";
import type {CellCoord} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type { Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";
import type { prepareCellShiftTableOwners } from "./prepare-cell-shift-table-owners";
import { prepareTableRemovalReferences } from "./prepare-structural-table-references";

export function prepareCellShiftTableReferences(document: Immutable<AuthoredWorkbook>,
  removed: ReturnType<typeof prepareCellShiftTableOwners>["removed"], budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView,
  ownerSurvives?: (sheetId: string, cell: CellCoord) => boolean) {
  budget.charge("maxMaterializedCells", removed.length);
  return prepareTableRemovalReferences(document, removed.map(({table, columns, entireTable}) => {
    budget.charge("maxMaterializedCells", columns.length);
    return {sheetId: table.sheetId, tableId: table.id, tableName: table.name, range: table.range,
      columnNames: columns.map(column => column.name), entireTable};
  }), budget, registry, ownerSurvives);
}
