import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import { decodeDocumentPivotRuleFormulas } from "./document-pivot-rule-formulas";
import { collectRuleFormulas, decodeDocumentRuleFormulaSlots } from "./document-rule-formula-slots";
import { ownData } from "../internal/owned-data";
import { decodeDocumentCellFormat } from "../model/authored-cell-format";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentConditionalFormatCondition } from "../model/document-conditional-format-condition";
import { readDocumentRecord as record } from "../model/document-record";

/** Preserve rule ordering and coordinate bases. Pivot ownership and derived
 * coverage must be checked by document composition after Pivot reconstruction. */
export function decodeDocumentConditionalFormats(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget, hostId = "", hostName = "") {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid conditional-format grid.");
  const coord = (input: unknown, historical = false) => {
    const value = record(input, ["row", "col"]);
    if (typeof value.row !== "number" || !Number.isSafeInteger(value.row) || value.row < 0 || value.row >= (historical ? MAX_ROWS : grid.rows)
      || typeof value.col !== "number" || !Number.isSafeInteger(value.col) || value.col < 0 || value.col >= (historical ? MAX_COLS : grid.cols)) throw new TypeError("Invalid conditional-format coordinate.");
    return {row: value.row, col: value.col};
  };
  const list = (input: unknown) => {
    if (!Array.isArray(input)) throw new TypeError("Expected conditional-format list.");
    budget.charge("maxMaterializedCells", input.length);
    const result: unknown[] = [];
    for (let index = 0; index < input.length; index++) {
      const field = Object.getOwnPropertyDescriptor(input, String(index));
      if (!field || !("value" in field)) throw new TypeError("Invalid conditional-format list entry.");
      result.push(field.value);
    }
    return result;
  };
  const ids = new Set<string>();
  return ownData(list(input).map(item => {
    const value = record(item, ["id", "priority", "ranges", "formulaAnchor", "scope", "condition", "format", "stopIfTrue", "formulaBindings", "pivotFormulas"]);
    if (typeof value.id !== "string" || !value.id.trim() || ids.has(value.id)
      || typeof value.priority !== "number" || !Number.isSafeInteger(value.priority) || value.priority < 0) throw new TypeError("Invalid conditional-format identity or priority.");
    ids.add(value.id);
    const ranges = list(value.ranges).map(item => {
      const range = record(item, ["start", "end"]);
      return {start: coord(range.start), end: coord(range.end)};
    });
    let scope: {kind: "pivotTableValues"; pivotTableId: string; measureId: string} | undefined;
    if (value.scope !== undefined) {
      const decoded = record(value.scope, ["kind", "pivotTableId", "measureId"]);
      if (decoded.kind !== "pivotTableValues" || typeof decoded.pivotTableId !== "string" || !decoded.pivotTableId.trim()
        || typeof decoded.measureId !== "string" || !decoded.measureId.trim()) throw new TypeError("Invalid conditional-format Pivot scope.");
      scope = {kind: "pivotTableValues", pivotTableId: decoded.pivotTableId, measureId: decoded.measureId};
    }
    if (!ranges.length && !scope) throw new TypeError("Conditional format requires coverage or a Pivot scope.");
    if (value.stopIfTrue !== undefined && typeof value.stopIfTrue !== "boolean") throw new TypeError("Invalid conditional-format stop flag.");
    const condition = decodeDocumentConditionalFormatCondition(value.condition);
    if (value.formulaBindings !== undefined && (!hostId || scope)) throw new TypeError("Formula bindings require an ordinary document rule owner.");
    const formulaBindings = value.formulaBindings === undefined ? undefined : decodeDocumentRuleFormulaSlots(value.formulaBindings,
      collectRuleFormulas({family: "conditionalFormat", value: condition}, budget), hostId, ranges, grid, budget);
    if (value.pivotFormulas !== undefined && (!scope || !hostId || !hostName || value.formulaAnchor === undefined || formulaBindings !== undefined))
      throw new TypeError("Pivot formula history requires a scoped document owner.");
    // Full report placement is checked after retained Pivot reconstruction.
    const pivotFormulas = value.pivotFormulas === undefined ? undefined : decodeDocumentPivotRuleFormulas(value.pivotFormulas,
      {scope: scope!, sheetId: hostId, sheetName: hostName}, condition, budget);
    return {id: value.id, ...(pivotFormulas === undefined ? {} : {pivotFormulas}), ...(formulaBindings === undefined ? {} : {formulaBindings}), priority: value.priority, ranges,
      condition, format: decodeDocumentCellFormat(value.format) ?? {},
      ...(value.formulaAnchor === undefined ? {} : {formulaAnchor: coord(value.formulaAnchor, formulaBindings !== undefined || scope !== undefined)}),
      ...(scope ? {scope} : {}), ...(value.stopIfTrue === undefined ? {} : {stopIfTrue: value.stopIfTrue})};
  }));
}
