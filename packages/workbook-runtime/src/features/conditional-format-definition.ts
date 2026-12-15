import {decodeConcreteRuleFormat} from "../model/authored-cell-format";
import {isCellCoordinate} from "@msheet/core/cell-address";
import { normalizeConditionalFormatRule } from "@msheet/conditional-formatting";
import type { CellCoord, ConditionalFormatRule } from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { CalculationBudget } from "../model/calculation-limits";
import { detachData } from "../internal/detach-data";
import { ownData, type Immutable } from "../internal/owned-data";

export type ConditionalFormatDefinition = Immutable<Omit<ConditionalFormatRule, "id" | "priority">>;

/** Validate one authored definition without identity allocation or publication.
 * Root composition must resolve/validate semantic Pivot ownership before calling
 * this participant; ranges for scoped rules are derived by that owner. */
export function prepareConditionalFormatDefinition(input: Immutable<ConditionalFormatDefinition>,
  identity: {readonly id: string; readonly priority: number}, grid: {readonly rows: number; readonly cols: number},
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget, retainedAnchor?: Immutable<CellCoord>) {
  const valid = (coord: {readonly row: number; readonly col: number} | undefined) => coord
    && Number.isSafeInteger(coord.row) && Number.isSafeInteger(coord.col)
    && coord.row >= 0 && coord.col >= 0 && coord.row < grid.rows && coord.col < grid.cols;
  if (!input || typeof input !== "object" || Array.isArray(input) || !Array.isArray(input.ranges))
    throw new TypeError("Expected a conditional-format definition with ranges.");
  if (!identity.id.trim() || !Number.isSafeInteger(identity.priority) || identity.priority < 0)
    throw new TypeError("Invalid conditional-format identity or priority.");
  if (Object.keys(input).some(key => !["ranges", "formulaAnchor", "stopIfTrue", "scope", "condition", "format"].includes(key)))
    throw new TypeError("Unexpected conditional-format definition field.");
  budget.charge("maxMaterializedCells", 1 + input.ranges.length);
  for (const range of input.ranges) {
    if (!range || range.sheet !== undefined || !valid(range.start) || !valid(range.end))
      throw new TypeError("Conditional-format ranges must be inside their owning worksheet.");
  }
  // Root composition may retain a historical basis after scope movement.
  // This exception cannot authorize a different newly supplied anchor.
  const retained = input.formulaAnchor && retainedAnchor
    && input.formulaAnchor.row === retainedAnchor.row && input.formulaAnchor.col === retainedAnchor.col
    && isCellCoordinate(retainedAnchor.row as number, retainedAnchor.col as number);
  if (input.formulaAnchor !== undefined && !valid(input.formulaAnchor) && !retained)
    throw new TypeError("Conditional-format formula anchor must be inside its worksheet.");
  if (input.stopIfTrue !== undefined && typeof input.stopIfTrue !== "boolean")
    throw new TypeError("Expected a boolean stop-if-true flag.");
  if (input.scope !== undefined && (!input.scope || input.scope.kind !== "pivotTableValues"
    || typeof input.scope.pivotTableId !== "string" || !input.scope.pivotTableId.trim()
    || typeof input.scope.measureId !== "string" || !input.scope.measureId.trim()))
    throw new TypeError("Invalid conditional-format Pivot scope.");
  if (!input.ranges.length && !input.scope) throw new TypeError("Expected conditional-format coverage.");
  // The domain normalizer owns condition vocabulary, formula syntax and visual
  // defaults. Its legacy input shape is tolerant; failures become a rejection
  // here instead of silently dropping the rule from authored state.
  let normalized: ConditionalFormatRule | null;
  try {
    normalized = normalizeConditionalFormatRule({...detachData<Omit<ConditionalFormatRule, "id" | "priority">>(input), ...identity, format: decodeConcreteRuleFormat(input.format) ?? {}}, identity.priority,
      {functionRegistry: registry});
  } catch { throw new TypeError("Invalid conditional-format condition or format."); }
  // Empty styles are valid for commands and documents: their ordering and
  // stopIfTrue can affect other rules even without a visual style.
  if (!normalized) throw new TypeError("Invalid conditional-format condition or format.");
  if (!normalized.formulaAnchor && normalized.ranges.length) {
    normalized.formulaAnchor = {...normalized.ranges[0].start};
  }
  return ownData(normalized);
}
