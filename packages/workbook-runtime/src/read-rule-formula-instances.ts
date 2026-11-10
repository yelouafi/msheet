import {translateFormulaReferences, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {CalculationLimitError} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";
import {requireFiniteRuleEnumeration} from "./features/rule-enumeration-limit";
import {readRuleFormulaRuns} from "./read-rule-formula-runs";

export interface WorkbookRuleFormulaQuery {
  readonly sheetId: string;
  readonly ruleId: string;
  readonly family: "conditionalFormat" | "validation";
  /** Host-imposed bound on covered cells before overlap deduplication. */
  readonly maxCells: number;
}

/** Expand the run contract for existing finite-instance consumers. Whole-rule
 * rejection remains independent of the caller's allowance and read budget. */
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
  // Bound whole rules still require a finite enumeration domain.
  let count = 0;
  for (const range of rule.ranges) {
    budget.charge("maxCellReads", 1);
    requireFiniteRuleEnumeration(range);
    count += (range.end.row - range.start.row + 1) * (range.end.col - range.start.col + 1);
    if (!Number.isSafeInteger(count) || count > query.maxCells) throw new CalculationLimitError("maxMaterializedCells");
  }
  const runs = readRuleFormulaRuns(state, {...query, maxRuns: query.maxCells}, registry, budget);
  if (!runs) return null;
  budget.charge("maxMaterializedCells", count * (rule.formulaBindings!.length + 1));
  const instances = [];
  for (const run of runs) for (let row = run.range.start.row; row <= run.range.end.row; row++) for (let col = run.range.start.col; col <= run.range.end.col; col++) {
    budget.charge("maxCellReads", 1);
    const formulas = run.formulas.map(({formula, input}) => {
      budget.charge("maxExpressionSteps", input.length);
      return {formula, input: translateFormulaReferences(input, row - run.range.start.row, col - run.range.start.col)};
    });
    instances.push({cell: {row, col}, formulas});
  }
  // Overlay rectangles may interleave rows. The finite API remains row-major.
  instances.sort((a, b) => {budget.charge("maxDependencyEdges", 1); return a.cell.row - b.cell.row || a.cell.col - b.cell.col;});
  return ownData(instances);
}
