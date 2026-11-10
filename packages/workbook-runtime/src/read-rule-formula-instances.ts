import {requireFiniteRuleEnumeration} from "./features/rule-enumeration-limit";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {CalculationLimitError} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {readStructuralFormulaBinding} from "./features/structural-formula-bindings";
import {prepareTableRangeReferences} from "./features/table-range-references";

export interface WorkbookRuleFormulaQuery {
  readonly sheetId: string;
  readonly ruleId: string;
  readonly family: "conditionalFormat" | "validation";
  /** Host-imposed bound on covered cells before overlap deduplication. */
  readonly maxCells: number;
}

/** Canonical formula instances at their actual caller coordinates. No file
 * format, UI geometry or evaluation result is involved in this read model. */
export function readRuleFormulaInstances(state: Immutable<WorkbookState>, query: WorkbookRuleFormulaQuery,
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget) {
  if (!Number.isSafeInteger(query.maxCells) || query.maxCells < 1) throw new TypeError("Invalid rule instance limit.");
  if (query.family !== "conditionalFormat" && query.family !== "validation") throw new TypeError("Invalid rule family.");
  const sheet = Object.hasOwn(state.document.sheets, query.sheetId) ? state.document.sheets[query.sheetId] : undefined;
  if (!sheet) throw new RangeError("Unknown worksheet.");
  const rules = query.family === "conditionalFormat" ? sheet.conditionalFormats : sheet.dataValidationRules;
  budget.charge("maxCellReads", rules?.length ?? 0);
  const rule = rules?.find(candidate => candidate.id === query.ruleId);
  if (!rule) throw new RangeError("Unknown rule.");
  if (!rule.formulaBindings?.length) return null;
  let count = 0;
  for (const range of rule.ranges) {
    budget.charge("maxCellReads", 1);
    requireFiniteRuleEnumeration(range);
    count += (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
    if (!Number.isSafeInteger(count) || count > query.maxCells) throw new CalculationLimitError("maxMaterializedCells");
  }
  budget.charge("maxMaterializedCells", count * (rule.formulaBindings.length + 1));
  const tables: Immutable<WorkbookState>["document"]["tables"][string][] = [];
  for (const id in state.document.tables) {
    budget.charge("maxMaterializedCells", 1);
    tables.push(state.document.tables[id]);
  }
  const seen = new Set<string>(), instances = [];
  for (const range of rule.ranges) for (let row = range.start.row; row <= range.end.row; row++) for (let col = range.start.col; col <= range.end.col; col++) {
    budget.charge("maxCellReads", 1);
    const key = `${row}:${col}`;
    if (seen.has(key)) continue;
    seen.add(key);
    const cell = {row, col};
    const formulas = rule.formulaBindings.map(slot => {
      budget.charge("maxCellReads", slot.bindings.length);
      const binding = slot.bindings.find(candidate => row >= candidate.range.start.row && row <= candidate.range.end.row
        && col >= candidate.range.start.col && col <= candidate.range.end.col);
      if (!binding) throw new TypeError("Missing rule formula caller.");
      let input = readStructuralFormulaBinding(binding, cell, budget, registry);
      for (const table of tables) {
        budget.charge("maxCellReads", 1);
        const includeImplicit = table.sheetId === query.sheetId && row >= table.range.start.row && row <= table.range.end.row
          && col >= table.range.start.col && col <= table.range.end.col;
        budget.charge("maxExpressionSteps", input.length);
        input = prepareTableRangeReferences(input, table, state.document.sheets[table.sheetId].name,
          {sheetId: query.sheetId, cell, includeImplicit}, budget);
      }
      return {formula: slot.formula, input};
    });
    instances.push({cell, formulas});
  }
  return ownData(instances);
}
