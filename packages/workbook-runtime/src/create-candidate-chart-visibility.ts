import {readSheetFilteredRows} from "./read-sheet-filtered-rows";
import { isWorksheetOutlineIndexHidden } from "@msheet/core/worksheet-outline";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import type { ChartVisibilityQueries } from "./features/chart-vector-visibility";

export function createCandidateChartVisibility(input: Immutable<WorkbookState>, budget: CalculationBudget) {
  const state = ownData(input), {sheets} = state.document;
  const sheet = (id: string) => {
    if (!Object.hasOwn(sheets, id)) throw new RangeError("Chart reference worksheet does not exist.");
    return sheets[id];
  };
  return {
      isRowFiltered(id, row) {sheet(id); return readSheetFilteredRows(state.document, id)?.[row] === true;},
      isRowHidden(id, row) {
        const source = sheet(id);
        if (source.hiddenRows?.[row] === true) return true;
        budget.charge("maxDependencyEdges", source.rowGroups?.length ?? 0);
        return isWorksheetOutlineIndexHidden(source.rowGroups, row);
      },
      isColumnHidden(id, col) {
        const source = sheet(id);
        if (source.hiddenColumns?.[col] === true) return true;
        budget.charge("maxDependencyEdges", source.columnGroups?.length ?? 0);
        return isWorksheetOutlineIndexHidden(source.columnGroups, col);
      },
  } satisfies ChartVisibilityQueries;
}
