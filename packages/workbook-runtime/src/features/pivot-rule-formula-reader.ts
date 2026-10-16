import {isCellCoordinate} from "@msheet/core/cell-address";
import type { CellCoord, ConditionalFormatCondition, ConditionalFormatPivotScope } from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotRuleFormulas } from "../model/pivot-rule-formulas";
import { decodeDocumentPivotRuleFormulas } from "./document-pivot-rule-formulas";
import { preparePivotConditionalFormatCoverage } from "./pivot-conditional-format-coverage";
import { readPivotFormulaProgram, readPivotThresholdFormulaProgram } from "./pivot-formula-program";

/** A validated program cannot represent one of the current result's callers. */
export class PivotFormulaPreflightError extends TypeError {
  constructor(cause: TypeError) {
    super(cause.message, {cause});
    this.name = "PivotFormulaPreflightError";
  }
}

/** One rule's formula capability for a settled result. Rule-wide threshold
 * evaluation uses a separate method and returns its own historical anchor.
 * Membership is rebuilt from semantic output, never retained from old ranges. */
export function createPivotRuleFormulaReader(input: {
  readonly scope: Immutable<ConditionalFormatPivotScope>;
  readonly condition: Immutable<ConditionalFormatCondition>;
  readonly formulas: Immutable<PivotRuleFormulas>;
  readonly report: {
    readonly id: string; readonly sheetId: string; readonly sheetName: string;
    readonly anchor: Immutable<CellCoord>;
    readonly measureIds: readonly string[];
    readonly cells: readonly {readonly offset: Immutable<CellCoord>; readonly coordinates?: {readonly measureId?: string}}[];
  };
  readonly grid: {readonly rows: number; readonly cols: number};
}, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  const {report, scope} = input;
  if (report.id !== scope.pivotTableId) throw new TypeError("Pivot formula report disagrees with its scope.");
  const formulas = decodeDocumentPivotRuleFormulas(input.formulas, {
    scope, sheetId: report.sheetId, sheetName: report.sheetName, anchor: report.anchor,
  }, input.condition, budget);
  budget.charge("maxDependencyEdges", report.measureIds.length);
  // Removed measures retain their authored rule and history with no callers.
  const ranges = report.measureIds.includes(scope.measureId) ? preparePivotConditionalFormatCoverage(scope, report.sheetId,
    report, input.grid, budget) : [];
  const programs = new Map(formulas.slots.map(slot => [slot.formula, slot.program]));
  const anchor = {row: report.anchor.row, col: report.anchor.col};
  const thresholds = ["colorScale", "dataBar", "iconSet"].includes(input.condition.type);
  return Object.freeze({
    /** Validate every currently applicable instance before publishing a move or
     * refreshed result. Repeat for each new result: semantic membership can grow
     * into offsets that had no caller in an earlier snapshot. */
    preflight() {
      try {
        let checkedInstances = 0;
        if (thresholds) {
          for (const program of programs.values()) {
            readPivotThresholdFormulaProgram(program, budget, registry); checkedInstances++;
          }
        } else for (const range of ranges) {
          budget.charge("maxCellReads", range.end.row - range.start.row + 1);
          for (let row = range.start.row; row <= range.end.row; row++) {
            for (const program of programs.values()) {
              readPivotFormulaProgram(program, {row: row - anchor.row, col: range.start.col - anchor.col}, budget, registry);
              checkedInstances++;
            }
          }
        }
        return {checkedInstances};
      } catch (error) {
        if (error instanceof TypeError) throw new PivotFormulaPreflightError(error);
        throw error;
      }
    },
    resolveThreshold(formula: string) {
      if (!thresholds) throw new TypeError("Pivot rule does not have rule-wide thresholds.");
      budget.charge("maxExpressionSteps", formula.length);
      const program = programs.get(formula);
      if (!program) throw new TypeError("Missing Pivot rule formula slot.");
      return readPivotThresholdFormulaProgram(program, budget, registry);
    },
    resolve(formula: string, cell: Immutable<CellCoord>) {
      if (thresholds) throw new TypeError("Pivot thresholds require rule-wide evaluation.");
      if (!isCellCoordinate(cell.row as number, cell.col as number))
        throw new TypeError("Invalid Pivot formula caller.");
      budget.charge("maxExpressionSteps", formula.length);
      const program = programs.get(formula);
      if (!program) throw new TypeError("Missing Pivot rule formula slot.");
      let member = false;
      for (const range of ranges) {
        budget.charge("maxCellReads", 1);
        if (cell.row >= range.start.row && cell.row <= range.end.row && cell.col >= range.start.col && cell.col <= range.end.col) {
          member = true; break;
        }
      }
      if (!member) throw new TypeError("Pivot formula caller is outside the current measure result.");
      return readPivotFormulaProgram(program, {row: cell.row - anchor.row, col: cell.col - anchor.col}, budget, registry).formula;
    },
  });
}
