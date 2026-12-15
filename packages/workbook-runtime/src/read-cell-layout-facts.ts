import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import type {CellFormat} from "@msheet/core/types";
import type {WorkbookCellLayoutFact} from "./create-workbook-snapshot";
import {selectCandidateCellLayer, type CandidateCellLayers} from "./features/candidate-cell";
import {readStoredCellFields, storedCellCoordinatesInRange, storedCellFieldsInRange} from "./internal/cell-store";
import type {CellFieldReader} from "./internal/cell-field";
import type {CalculationBudget} from "./model/calculation-limits";

// Frozen paths reuse the packed graph's template-field cache across records.
const contentKindPath = Object.freeze(["content", "kind"]);
const literalValuePath = Object.freeze(["content", "value"]);
const alignPath = Object.freeze(["format", "align"]);
const valuePath = Object.freeze(["value"]);
const spillPath = Object.freeze(["spill"]);

/** Project only primitive layout fields from the captured content layers. No
 * packed records or public cell values are decoded, copied or retained. */
export function readCellLayoutFacts(input: CandidateCellLayers, top: number, left: number, bottom: number, right: number,
  budget: CalculationBudget): readonly WorkbookCellLayoutFact[] {
  // The dense region API charges physical positions, even when storage is sparse.
  budget.charge("maxCellReads", (bottom - top + 1) * (right - left + 1));
  const visited = input.calculated || input.generated?.cells ? new Set<CellKey>() : undefined;
  const facts: WorkbookCellLayoutFact[] = [];
  function append(row: number, col: number, authored?: CellFieldReader) {
    if (visited) {
      const key = packCellKey(row, col);
      if (visited.has(key)) return;
      visited.add(key);
    }
    const calculated = input.calculated ? readStoredCellFields(input.calculated, row, col) : undefined;
    const generated = input.generated?.cells ? readStoredCellFields(input.generated.cells, row, col) : undefined;
    const layer = selectCandidateCellLayer(Boolean(generated), input.generated?.regions, row, col, budget,
      authored?.(contentKindPath), Boolean(calculated), calculated?.(spillPath) !== undefined);
    const hasValue = layer === "generated" ? generated!(valuePath) !== null
      : layer === "calculated" ? calculated!(valuePath) !== null
      : layer === "literal" ? authored!(literalValuePath) !== null : false;
    const align = authored?.(alignPath) as CellFormat["align"];
    facts.push(Object.freeze({row, col, hasValue, ...(align === undefined ? {} : {align})}));
  }
  for (const [row, col, authored] of storedCellFieldsInRange(input.cells, top, left, bottom, right)) append(row, col, authored);
  for (const store of [input.calculated, input.generated?.cells ?? null]) {
    if (!store) continue;
    for (const [row, col] of storedCellCoordinatesInRange(store, top, left, bottom, right))
      if (!visited!.has(packCellKey(row, col))) append(row, col);
  }
  facts.sort((a, b) => a.row - b.row || a.col - b.col);
  return Object.freeze(facts);
}
