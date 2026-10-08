import {readEnvironmentNumeric} from "./formula-environment";
import { colToLetter } from "@msheet/core/cell-address";
import { isNumericValue, type NumericBackend } from "@msheet/core/numeric";
import { SpreadsheetError } from "@msheet/core/errors";
import type { CellCoord, CellValue } from "@msheet/core/types";
import { localizeFormulaInput, serializeSheetName, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { PivotDataQuery } from "@msheet/pivot";
import type { Immutable } from "./internal/owned-data";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { restoreDomainData } from "./model/domain-data";
import { createPivotDataResolver } from "./features/pivot-data-resolver";

const quote = (value: string) => `"${value.replace(/"/g, '""')}"`;
function serialize(value: CellValue, numericBackend: NumericBackend): string | null {
  if (isNumericValue(value)) return numericBackend.toCanonicalString(value);
  if (typeof value === "string") return quote(value);
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  return null;
}

/** Prefer a semantic query only when the retained report resolves it uniquely. */
export function readPivotFormulaReference(state: Immutable<WorkbookState>, registry: FormulaFunctionRegistryReadView,
  sheetId: string, coord: Readonly<CellCoord>, editingSheetId: string, budget: CalculationBudget): string | null {
  const numericBackend = readEnvironmentNumeric(registry);
  if (!registry.getFunctionDefinition("getpivotdata")) return null;
  for (const owner of Object.values(state.document.pivotTables)) {
    budget.charge("maxCellReads", 1);
    const retained = state.calculation.pivots[owner.id];
    if (owner.sheetId !== sheetId || !retained) continue;
    const row = coord.row - owner.anchor.row, col = coord.col - owner.anchor.col;
    if (row < 0 || col < 0 || row >= retained.layout.height || col >= retained.layout.width) continue;
    budget.charge("maxCellReads", retained.layout.cells.length);
    const coordinates = retained.layout.cells.find(cell => cell.offset.row === row && cell.offset.col === col)?.coordinates;
    if (!coordinates) return null;
    budget.charge("maxCellReads", retained.result.measures.length + retained.fields.length);
    const measure = retained.result.measures.find(measure => measure.id === coordinates.measureId);
    if (!measure) return null;
    const fields = new Map(retained.fields.map(field => [field.id, field.name]));
    const items: NonNullable<PivotDataQuery["items"]>[number][] = [];
    const args = [quote(measure.caption)];
    const anchor = `$${colToLetter(owner.anchor.col)}$${owner.anchor.row + 1}`;
    args.push(sheetId === editingSheetId ? anchor : `${serializeSheetName(state.document.sheets[sheetId].name)}!${anchor}`);
    for (const member of [...coordinates.row, ...coordinates.column]) {
      budget.charge("maxCellReads", 1);
      const field = fields.get(member.fieldId), item = restoreDomainData<CellValue>(member.displayValue);
      const encoded = serialize(item, numericBackend);
      if (!field || encoded === null) return null;
      items.push({field, item}); args.push(quote(field), encoded);
    }
    const settings = state.document.settings;
    const value = createPivotDataResolver(state.document.pivotTables, state.calculation.pivots, budget, settings.locale, numericBackend)(
      sheetId, owner.anchor.row, owner.anchor.col, {dataField: measure.caption, items});
    if (value instanceof SpreadsheetError) return null;
    const canonical = `=GETPIVOTDATA(${args.join(",")})`;
    budget.charge("maxExpressionSteps", canonical.length);
    return localizeFormulaInput(canonical, {...settings, functionRegistry: registry}).slice(1);
  }
  return null;
}
