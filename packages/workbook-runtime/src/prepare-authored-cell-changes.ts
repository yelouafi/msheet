import { isGridSize } from "@msheet/core/cell-address";
import {PackedCellCodec} from "./internal/packed-cell-codec";
import {runPivotCalculationPlan, type PivotCalculationPlan} from "./internal/pivot-calculation-plan";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {renameTableColumnsRefsInFormula, type FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {CellEditor, readStoredCell, type CellChange, type CellStore} from "./internal/cell-store";
import {equalData} from "./internal/equal-data";
import {ownData, type Immutable} from "./internal/owned-data";
import type {Preparation} from "./internal/command-coordinator";
import type {AuthoredCell, WorkbookState} from "./model/workbook";
import {CalculationLimitError, type CalculationBudget, type CalculationLimits} from "./model/calculation-limits";
import {prepareNameGridGrowth} from "./features/name-grid-growth";
import {prepareTableTotalOverrides} from "./features/table-total-overrides";
import {prepareTableFormulaOverrides} from "./features/table-column-formula";
import {prepareTableHeaders} from "./features/table-headers";
import {prepareFormulaRewrite} from "./features/sheet-references";
import {planCalculatedState} from "./prepare-calculated-state";

type PreparedCells = {
  readonly cells: CellStore<AuthoredCell>; readonly changes: readonly CellChange<AuthoredCell>[];
  readonly requiredRows: number; readonly requiredCols: number;
  /** Direct writes only; automatic dependency rewrites must not become overrides. */
  readonly tableOverrideChanges?: readonly CellChange<AuthoredCell>[];
};

/** Single-sheet host entry point; settlement is shared with workbook-wide moves. */
export function* planAuthoredCellChanges(state: Immutable<WorkbookState>, sheetId: string, prepared: PreparedCells,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget, options: {readonly placement?: boolean; readonly visibilityChanged?: boolean} = {}): PivotCalculationPlan<Preparation<WorkbookState>> {
  return yield* planAuthoredWorkbookChanges(state, {[sheetId]: prepared}, registry, limits, budget, options);
}

/** Install every final authored store before normalizing headers, rewriting
 * structured references and calculating. All work remains provisional. */
export function* planAuthoredWorkbookChanges(state: Immutable<WorkbookState>, prepared: Readonly<Record<string, PreparedCells>>,
  registry: FormulaFunctionRegistryReadView, limits: CalculationLimits, budget: CalculationBudget, options: {readonly incremental?: boolean; readonly placement?: boolean; readonly visibilityChanged?: boolean} = {}): PivotCalculationPlan<Preparation<WorkbookState>> {
  const document = state.document, sheets = {...document.sheets};
  const changes: Record<string, readonly CellChange<AuthoredCell>[]> = {};
  let tables = document.tables;
  let normalizedHeaders = false;
  // A placement writes its sources into the target: those writes, not the automatic rewrites around them.
  const placed: Record<string, readonly CellChange<AuthoredCell>[]> = {};
  if (options.placement) for (const [id, input] of Object.entries(prepared)) placed[id] = input.tableOverrideChanges ?? input.changes;
  const renamed: ReturnType<typeof prepareTableHeaders>["renamed"] = [];
  try {
    for (const sheetId of Object.keys(prepared)) {
      const sheet = document.sheets[sheetId], input = prepared[sheetId];
      if (!sheet) throw new TypeError("Missing authored-cell change worksheet.");
      if (!isGridSize(Math.max(sheet.gridRows, input.requiredRows), Math.max(sheet.gridCols, input.requiredCols))) throw new TypeError("Invalid authored-cell grid extent.");
      sheets[sheetId] = {...sheet, cells: input.cells,
        gridRows: Math.max(sheet.gridRows, input.requiredRows), gridCols: Math.max(sheet.gridCols, input.requiredCols)};
    }
    const namedRanges = prepareNameGridGrowth(document.namedRanges, document.sheets, sheets, budget);
    for (const sheetId of Object.keys(prepared)) {
      const sheet = document.sheets[sheetId], input = prepared[sheetId];
      const overrideChanges = input.tableOverrideChanges ?? input.changes;
      const totals = prepareTableTotalOverrides(tables, sheetId, overrideChanges, budget);
      const overrides = prepareTableFormulaOverrides(totals, sheetId, overrideChanges, budget);
      const headers = prepareTableHeaders(overrides, sheetId, input.cells, input.changes, budget, sheet);
      if (sheet.protection && headers.renamed.length)
        return {status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit changing table headers."};
      tables = headers.tables; renamed.push(...headers.renamed);
      if (!headers.changes.length) {changes[sheetId] = input.changes; continue;}
      normalizedHeaders = true;
      // Reconcile normalization against the original store. No transient header
      // formulas or overwritten input values enter the formula plan.
      const normalized = new CellEditor<AuthoredCell>(sheet.cells, new PackedCellCodec<AuthoredCell>());
      for (const change of [...input.changes, ...headers.changes]) {
        const final = readStoredCell<AuthoredCell>(headers.cells, change.row, change.col);
        const original = readStoredCell<AuthoredCell>(sheet.cells, change.row, change.col);
        if (equalData(final, original)) continue;
        if (final.present) normalized.set(change.row, change.col, final.value);
        else normalized.delete(change.row, change.col);
      }
      const settled = normalized.finish();
      sheets[sheetId] = {...sheets[sheetId], cells: settled.cells};
      changes[sheetId] = settled.changes;
    }
    if (normalizedHeaders && !renamed.length && tables === document.tables && namedRanges === document.namedRanges
      && Object.values(changes).every(list => !list.length)
      && Object.keys(prepared).every(id => sheets[id].gridRows === document.sheets[id].gridRows && sheets[id].gridCols === document.sheets[id].gridCols))
      return {status: "unchanged"};
    if (renamed.length) {
      const rewritten = prepareFormulaRewrite({sheets, programs: state.calculation.programs, names: namedRanges,
        tables, additionalCells: changes, budget,
        bindingTransform: {kind: "renameTableColumns", tables: renamed.map(({table, renames}) => ({
          sheetId: table.sheetId, tableName: table.name, range: table.range, renames}))},
        rewrite: (formula, owner) => {
          for (const {table, renames} of renamed) {
            const includeImplicit = owner.tableId === table.id || (owner.sheetId === table.sheetId && owner.cell !== undefined && isCoordInBounds(normalizeBounds(table.range), owner.cell));
            formula = renameTableColumnsRefsInFormula(formula, {tableName: table.name, renames, includeImplicit});
          }
          return formula;
        }});
      for (const [sheetId, rewrittenChanges] of Object.entries(rewritten.changes))
        changes[sheetId] = [...(changes[sheetId] ?? []), ...rewrittenChanges];
      return yield* planCalculatedState(ownData({...state, document: {...document, sheets: rewritten.sheets,
        tables: rewritten.tables, namedRanges: rewritten.names}}), changes, registry, limits, budget, false, {placed, visibilityChanged: options.visibilityChanged});
    }
    return yield* planCalculatedState({...state, document: {...document, sheets, namedRanges, tables}}, changes, registry, limits, budget, options.incremental ?? true, {placed, visibilityChanged: options.visibilityChanged});
  } catch (error) {
    if (error instanceof CalculationLimitError) return {status: "rejected", code: "calculationLimit", message: error.message};
    throw error;
  }
}

export function prepareAuthoredCellChanges(...args: Parameters<typeof planAuthoredCellChanges>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planAuthoredCellChanges(...args));
}

export function prepareAuthoredWorkbookChanges(...args: Parameters<typeof planAuthoredWorkbookChanges>): Preparation<WorkbookState> {
  return runPivotCalculationPlan(planAuthoredWorkbookChanges(...args));
}
