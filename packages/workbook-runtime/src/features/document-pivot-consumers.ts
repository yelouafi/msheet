import { decodeDocumentPivotRuleFormulas } from "./document-pivot-rule-formulas";
import { getPivotThresholdFormulaPlacement } from "./pivot-formula-program";
import type { NamedRange } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredSheet, AuthoredPivot, CalculatedPivot } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import { validateDocumentDerivedData } from "../model/document-derived-data";
import { preparePivotConditionalFormatCoverage } from "./pivot-conditional-format-coverage";

/** Check saved materialized references against validated retained results before
 * formula replay can synchronize them. Loading rejects divergence, not repairs it. */
export function validateDocumentPivotConsumers(
  names: Readonly<Record<string, Immutable<NamedRange>>>,
  sheets: Readonly<Record<string, Immutable<Pick<AuthoredSheet, "id" | "gridRows" | "gridCols" | "conditionalFormats"> & {readonly name?: string}>>>,
  pivots: Readonly<Record<string, Immutable<Pick<AuthoredPivot, "id" | "sheetId" | "anchor">>>>,
  results: Readonly<Record<string, Immutable<Pick<CalculatedPivot, "layout" | "definition">>>>,
  budget: CalculationBudget,
) {
  function owner(id: string) {
    if (!Object.hasOwn(pivots, id) || !Object.hasOwn(results, id)) throw new TypeError("Missing Pivot consumer owner or retained result.");
    return {pivot: pivots[id], result: results[id]};
  }
  for (const name of Object.values(names)) {
    budget.charge("maxCellReads", 1);
    // Broken names retain their former owner as document history. Only live
    // names must resolve to a current Pivot result and its materialized range.
    if (!name.source || name.referenceError === "#REF!") continue;
    const {pivot, result} = owner(name.source.pivotTableId);
    const {width, height} = result.layout;
    // An empty result has no rectangle. Preserve its last materialized name,
    // matching the existing consumer lifecycle rather than inventing coverage.
    if (!width || !height) continue;
    validateDocumentDerivedData({sheetId: name.sheetId, start: name.start, end: name.end},
      {sheetId: pivot.sheetId, start: pivot.anchor,
        end: {row: pivot.anchor.row + height - 1, col: pivot.anchor.col + width - 1}}, budget);
  }
  for (const sheet of Object.values(sheets)) {
    budget.charge("maxCellReads", 1);
    for (const rule of sheet.conditionalFormats ?? []) {
      budget.charge("maxCellReads", 1);
      if (!rule.scope) continue;
      const {pivot, result} = owner(rule.scope.pivotTableId);
      if (pivot.sheetId !== sheet.id) throw new TypeError("Conditional-format Pivot belongs to another worksheet.");
      if (rule.pivotFormulas) {
        const formulas = decodeDocumentPivotRuleFormulas(rule.pivotFormulas,
          {scope: rule.scope, sheetId: sheet.id, sheetName: sheet.name ?? "", anchor: pivot.anchor}, rule.condition, budget);
        for (const slot of formulas.slots) validateDocumentDerivedData(rule.formulaAnchor,
          getPivotThresholdFormulaPlacement(slot.program, budget).cell, budget);
      }
      budget.charge("maxMaterializedCells", result.definition.measures.length);
      const measureIds = result.definition.measures.map(measure => measure.id);
      // Removed measures retain their semantic rule with empty coverage.
      const ranges = measureIds.includes(rule.scope.measureId)
        ? preparePivotConditionalFormatCoverage(rule.scope, sheet.id, {...pivot, measureIds, cells: result.layout.cells},
          {rows: sheet.gridRows, cols: sheet.gridCols}, budget) : [];
      validateDocumentDerivedData(rule.ranges, ranges, budget);
    }
  }
}
