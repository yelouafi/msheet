import {equalData} from "./internal/equal-data";
import {readSheetRowVisibility} from "./read-sheet-filtered-rows";
import type {DocumentFormulaFeed} from "./internal/document-formula-feed";
import { prepareNameGridGrowth } from "./features/name-grid-growth";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { planCalculation, prepareCalculation } from "./features/calculation";
import { runPivotCalculationPlan, type PivotCalculationPlan } from "./internal/pivot-calculation-plan";
import { preparePivotProjection } from "./features/pivot-projection";
import { preparePivotResultNames } from "./features/pivot-result-names";
import type { AuthoredCell, WorkbookState, FormulaEvaluationInput } from "./model/workbook";
import type { Immutable } from "./internal/owned-data";
import type { CellChange, CellStore } from "./internal/cell-store";
import type { Preparation } from "./internal/command-coordinator";
import { createEvaluationRandom } from "./internal/evaluation-random";
import { CalculationLimitError, type CalculationLimits, type CalculationBudget } from "./model/calculation-limits";

/** Root orchestration, never a feature capability. Derive and assemble a
 * candidate version without publishing or modifying its authored input. */
export function* planCalculatedState(
  candidate: Immutable<WorkbookState>,
  changes: Readonly<Record<string, Iterable<CellChange<AuthoredCell>>>>,
  registry: FormulaFunctionRegistryReadView,
  limits: CalculationLimits,
  budget: CalculationBudget,
  incremental = false,
  options: {readonly documentFormulaFeed?: DocumentFormulaFeed; readonly pivotDataChanged?: boolean; readonly includeVolatile?: boolean; readonly visibilityChanged?: boolean; readonly replayEvaluations?: Readonly<Record<string, CellStore<FormulaEvaluationInput>>>; readonly initialLiteralProjectionSheets?: readonly string[];
    /** Spills that hold their cells where the candidate's anchors moved (structural edits); default: the candidate's own. */
    readonly claims?: Readonly<Record<string, CellStore<{readonly height: number; readonly width: number}>>>;
    /** The cells a placement command (paste, fill, move target) wrote: an anchor among them whose formula changed is a newcomer and holds nothing. */
    readonly placed?: Readonly<Record<string, Iterable<CellChange<AuthoredCell>>>>} = {},
): PivotCalculationPlan<Preparation<WorkbookState>> {
  let document = candidate.document;
  const visibility = Object.fromEntries(Object.keys(document.sheets).map(id => [id, readSheetRowVisibility(document, id)]));
  const visibilityChanged = !equalData(visibility, candidate.calculation.visibility);
  let calculation: ReturnType<typeof prepareCalculation>;
  let generated: ReturnType<typeof preparePivotProjection>;
  try {
    generated = preparePivotProjection(Object.entries(candidate.calculation.pivots).map(([id, result]) => {
      const pivot = document.pivotTables[id];
      if (!pivot) throw new Error("Calculated Pivot has no authored owner.");
      return {id, sheetId: pivot.sheetId, anchor: pivot.anchor, layout: result.layout};
    }), candidate.calculation.generated, budget);
    const namedRanges = preparePivotResultNames(document.namedRanges, document.pivotTables, candidate.calculation.pivots, budget);
    const namesChanged = namedRanges !== document.namedRanges;
    if (namesChanged) document = {...document, namedRanges};
    calculation = yield* planCalculation({
      pivots: document.pivotTables, pivotResults: candidate.calculation.pivots, pivotDataChanged: options.pivotDataChanged,
      replayEvaluations: options.replayEvaluations, evaluation: candidate.evaluation, previousEvaluations: candidate.calculation.formulaEvaluations,
      tables: document.tables, previousTables: candidate.calculation.tableDefinitions,
      filteredRows: Object.fromEntries(Object.entries(visibility).map(([id, value]) => [id, value.filteredRows])),
      filterMode: Object.fromEntries(Object.entries(visibility).map(([id, value]) => [id, value.filterMode])), visibilityChanged: options.visibilityChanged || visibilityChanged,
      sheets: document.sheets, names: document.namedRanges, previousCells: candidate.calculation.cells,
      previousVolatileFormulas: candidate.calculation.volatileFormulas, previousSpillAnchors: candidate.calculation.spillAnchors,
      claims: options.claims, placed: options.placed,
      previousReadIndex: candidate.calculation.readIndex, previousPrograms: candidate.calculation.programs, previousDependencies: candidate.calculation.dependencies, changes,
      initialLiteralProjectionSheets: options.initialLiteralProjectionSheets, documentFormulaFeed: options.documentFormulaFeed,
      generated, previousGenerated: candidate.calculation.generated,
      settings: document.settings, registry, limits, budget, full: !incremental || namesChanged, includeVolatile: options.includeVolatile,
      createRandomSource: (sheetId, row, col) => createEvaluationRandom(candidate.evaluation.randomSeed, ["cell", sheetId, row, col]),
    });
  } catch (error) {
    if (error instanceof CalculationLimitError) return { status: "rejected", code: "calculationLimit", message: error.message };
    throw error;
  }
  const sheets = { ...document.sheets };
  for (const [id, grid] of Object.entries(calculation.requiredGrid)) {
    const current = sheets[id];
    if (grid.rows > current.gridRows || grid.cols > current.gridCols) sheets[id] = {
      ...current, gridRows: Math.max(grid.rows, current.gridRows), gridCols: Math.max(grid.cols, current.gridCols),
    };
  }
  let namedRanges = document.namedRanges;
  try { namedRanges = prepareNameGridGrowth(namedRanges, document.sheets, sheets, budget); }
  catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
  return { status: "prepared", state: {
    ...candidate, document: { ...document, sheets, namedRanges },
    calculation: { ...candidate.calculation, visibility, formulaEvaluations: calculation.formulaEvaluations, tableDefinitions: document.tables, generated, cells: calculation.cells, programs: calculation.programs, dependencies: calculation.dependencies, readIndex: calculation.readIndex, volatileFormulas: calculation.volatileFormulas, spillAnchors: calculation.spillAnchors },
  } };
}

export function prepareCalculatedState(...args: Parameters<typeof planCalculatedState>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planCalculatedState(...args));
}
