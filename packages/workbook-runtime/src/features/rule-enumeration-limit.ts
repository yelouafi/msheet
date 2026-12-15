import {spansWholeAxis} from "@msheet/core/cell-address";
import type {CellRange} from "@msheet/core/types";
import {CalculationLimitError} from "../model/calculation-limits";

/** Whole-axis formula-instance enumeration awaits a2's compressed tails.
 * Refuse before scanning, even when a caller supplies a larger budget. */
export function requireFiniteRuleEnumeration(range: Readonly<CellRange>) {
  if (spansWholeAxis(range, "row") || spansWholeAxis(range, "col")) throw new CalculationLimitError("maxCellReads");
}
