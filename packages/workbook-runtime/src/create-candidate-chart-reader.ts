import { createCandidateChartVisibility } from "./create-candidate-chart-visibility";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import type { WorkbookReferenceArea } from "./model/reference-read";
import { ownData, type Immutable } from "./internal/owned-data";
import { storeDomainData } from "./model/domain-data";
import { readCandidateCell } from "./features/candidate-cell";
import { readReferenceCells } from "./read-reference-cells";

/** Operation-scoped reads of one owned version. No mutation or publication
 * capability is exposed; all work shares the caller's budget. */
export function createCandidateChartReader(input: Immutable<WorkbookState>, limits: CalculationLimits, budget: CalculationBudget) {
  const state = ownData(input), {sheets} = state.document;
  const sheet = (id: string) => {
    if (!Object.hasOwn(sheets, id)) throw new RangeError("Chart reference worksheet does not exist.");
    return sheets[id];
  };
  const sheetSize = (id: string) => {
    const source = sheet(id);
    return {rows: source.gridRows, cols: source.gridCols};
  };
  return {
    sheetSize,
    readAreas: (areas: readonly WorkbookReferenceArea[]) => readReferenceCells(areas, limits, budget, {
      sheetSize,
      readCell(id, row, col) {
        const cell = readCandidateCell({cells: sheet(id).cells, calculated: state.calculation.cells[id] ?? null,
          generated: state.calculation.generated[id]}, row, col, budget);
        return cell === undefined ? undefined : storeDomainData(cell);
      },
    }),
    visibility: createCandidateChartVisibility(state, budget),
  };
}
