import { extractFormulaRefs, getFormulaExpression, resolveStructuredReferenceBounds,
  type FormulaFunctionRegistryReadView, type StructuredReferenceContext } from "@msheet/formula-language";
import { SpreadsheetError } from "@msheet/core/errors";
import type { CellCoord } from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import { CalculationLimitError, type CalculationBudget } from "./model/calculation-limits";
import { resolveStaticNamedReference } from "./features/static-named-reference";

/** Resolve logical highlights without reading or enumerating referenced cells. */
export function readFormulaReferences(state: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  sheetId: string, cell: Readonly<CellCoord>, input: string, budget: CalculationBudget) {
  const document = state.document, sheet = Object.hasOwn(document.sheets, sheetId) ? document.sheets[sheetId] : undefined;
  if (!sheet || !Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col) || cell.row < 0 || cell.col < 0
    || cell.row >= sheet.gridRows || cell.col >= sheet.gridCols) throw new RangeError("Invalid formula-reference cell.");
  if (typeof input !== "string") throw new TypeError("Expected formula-reference input.");
  budget.charge("maxExpressionSteps", input.length);
  const expression = getFormulaExpression(input);
  if (expression === null) return ownData([]);
  // The tolerant extractor catches parser/resolver errors. Limit exhaustion
  // must instead escape the query, including when a fallback retries a name.
  let exhausted: CalculationLimitError | undefined;
  const guarded = <T>(read: () => T): T => {
    if (exhausted) throw exhausted;
    try { return read(); }
    catch (error) { if (error instanceof CalculationLimitError) exhausted = error; throw error; }
  };
  const refs = extractFormulaRefs(expression, {...document.settings, functionRegistry: registry, compactRanges: true,
    resolveDefinedName: (name, qualifier) => guarded(() => {
      const resolved = resolveStaticNamedReference(document.namedRanges, document.sheets, sheetId, name, budget,
        qualifier, document.settings.workbookName);
      return resolved.status === "resolved" ? resolved.areas.map(area => ({sheet: document.sheets[area.sheetId].name,
        cells: [{...area.range.start}, {...area.range.end}]})) : null;
    }),
    resolveStructuredReference: reference => guarded(() => {
      for (const table of Object.values(document.tables)) budget.charge("maxExpressionSteps", table.columns.length + table.name.length + 1);
      const resolved = resolveStructuredReferenceBounds(reference, {tables: document.tables as StructuredReferenceContext["tables"],
        currentSheetId: sheetId, currentCell: {...cell}});
      if (resolved instanceof SpreadsheetError || !Object.hasOwn(document.sheets, resolved.sheetId)) return null;
      return {sheet: document.sheets[resolved.sheetId].name,
        cells: [{...resolved.bounds.topLeft}, {...resolved.bounds.bottomRight}]};
    }),
  });
  if (exhausted) throw exhausted;
  budget.charge("maxMaterializedCells", refs.reduce((count, ref) => count + ref.cells.length, 0));
  return ownData(refs);
}
export type WorkbookFormulaReferences = ReturnType<typeof readFormulaReferences>;
