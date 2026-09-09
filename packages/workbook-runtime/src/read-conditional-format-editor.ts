import {normalizeConditionalFormatFormulaInput} from "@msheet/conditional-formatting";
import {canonicalizeFormulaInput, localizeFormulaInput, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {CellCoord, ConditionalFormatPivotScope} from "@msheet/core/types";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";

export function readConditionalFormatFormulaInput(state: Immutable<WorkbookState>, input: string,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget, source: "authored" | "draft" = "draft") {
  if (typeof input !== "string") throw new TypeError("Expected a formula input.");
  budget.charge("maxExpressionSteps", input.length);
  const text = input.trim(), options = {...state.document.settings, functionRegistry: registry};
  const canonical = ["", "=", "+"].includes(text) ? null : normalizeConditionalFormatFormulaInput(
    source === "authored" ? text : canonicalizeFormulaInput(text.startsWith("=") || text.startsWith("+") ? text : `=${text}`, options),
    {functionRegistry: registry});
  return ownData({canonical, localized: canonical === null ? input : localizeFormulaInput(canonical, options)});
}

export type ConditionalFormatPivotScopeQuery = Immutable<ConditionalFormatPivotScope>
  | {readonly sheetId: string; readonly cell: Readonly<CellCoord>};

export function readConditionalFormatPivotScope(state: Immutable<WorkbookState>, query: ConditionalFormatPivotScopeQuery,
  budget: CalculationBudget) {
  const describe = (pivotId: string, measureId: string) => {
    const pivot = Object.hasOwn(state.document.pivotTables, pivotId) ? state.document.pivotTables[pivotId] : undefined;
    if (!pivot) return null;
    budget.charge("maxDependencyEdges", pivot.definition.measures.length);
    const measure = pivot.definition.measures.find(measure => measure.id === measureId);
    return measure ? ownData({pivotTableName: pivot.name, measureCaption: measure.caption,
      scope: {kind: "pivotTableValues" as const, pivotTableId: pivotId, measureId}}) : null;
  };
  if ("kind" in query) return describe(query.pivotTableId, query.measureId);
  for (const owner of Object.values(state.document.pivotTables)) {
    budget.charge("maxCellReads", 1);
    const layout = state.calculation.pivots[owner.id]?.layout;
    if (owner.sheetId !== query.sheetId || !layout) continue;
    const row = query.cell.row - owner.anchor.row, col = query.cell.col - owner.anchor.col;
    if (row < 0 || col < 0 || row >= layout.height || col >= layout.width) continue;
    for (const cell of layout.cells) {
      budget.charge("maxCellReads", 1);
      if (cell.offset.row === row && cell.offset.col === col && cell.coordinates?.measureId)
        return describe(owner.id, cell.coordinates.measureId);
    }
  }
  return null;
}
