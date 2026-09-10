import {canResolvePivotDrillThrough, resolvePivotDrillThrough, type PivotDrillThroughResult,
  type PivotResult, type PivotTableSourceSnapshot, type PivotDefinition, type PivotTabularLayoutCell} from "@msheet/pivot";
import type {NumericBackend} from "@msheet/core/numeric";
import type {CellCoord} from "@msheet/core/types";
import type {Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";
import type {StoredDomain} from "./model/value";
import type {CalculationBudget} from "./model/calculation-limits";
import {restoreDomainData, storeDomainData} from "./model/domain-data";

export type WorkbookPivotDetails = Immutable<StoredDomain<PivotDrillThroughResult>>;
export function readPivotDetails(state: Immutable<WorkbookState>, sheetId: string, cell: Readonly<CellCoord>,
  budget: CalculationBudget, numericBackend: NumericBackend, eligibilityOnly: true): boolean;
export function readPivotDetails(state: Immutable<WorkbookState>, sheetId: string, cell: Readonly<CellCoord>,
  budget: CalculationBudget, numericBackend: NumericBackend, eligibilityOnly: false): WorkbookPivotDetails;

/** A bounded read of one published result. Never consults live source cells. */
export function readPivotDetails(state: Immutable<WorkbookState>, sheetId: string, cell: Readonly<CellCoord>,
  budget: CalculationBudget, numericBackend: NumericBackend, eligibilityOnly: boolean) {
  for (const id in state.document.pivotTables) {
    if (!Object.hasOwn(state.document.pivotTables, id)) continue;
    budget.charge("maxCellReads", 1);
    const report = state.document.pivotTables[id], retained = state.calculation.pivots[id];
    if (report.sheetId !== sheetId || !retained) continue;
    const row = cell.row - report.anchor.row, col = cell.col - report.anchor.col;
    if (row < 0 || col < 0 || row >= retained.layout.height || col >= retained.layout.width) continue;
    let selected: typeof retained.layout.cells[number] | undefined;
    for (const candidate of retained.layout.cells) {
      budget.charge("maxCellReads", 1);
      if (candidate.offset.row === row && candidate.offset.col === col) {selected = candidate; break;}
    }
    if (!selected?.coordinates) return eligibilityOnly ? false : failure("notValueCell", id);
    const semantic = {cells: retained.result.cells, groupCells: retained.result.groupCells};
    reserveRestore(semantic, budget); reserveRestore(selected, budget);
    const result = restoreDomainData<Pick<PivotResult, "cells" | "groupCells">>(semantic);
    const layoutCell = restoreDomainData<PivotTabularLayoutCell>(selected);
    // Eligibility checks semantic values only; source rows are not materialized.
    if (eligibilityOnly) return canResolvePivotDrillThrough({result},
      {sheetId: retained.sourceSnapshot.sheetId, fields: [], records: [], sourceRows: []}, layoutCell, numericBackend);
    reserveRestore(retained.sourceSnapshot, budget); reserveRestore(retained.definitionSnapshot, budget);
    const snapshot = restoreDomainData<PivotTableSourceSnapshot>(retained.sourceSnapshot);
    const definition = restoreDomainData<PivotDefinition>(retained.definitionSnapshot);
    budget.charge("maxCellReads", snapshot.records.length * (snapshot.fields.length + 1));
    const details = resolvePivotDrillThrough({id, name: report.name, definition}, {result}, snapshot, layoutCell,
      {numericBackend, locale: retained.locale, allocation: {reserveCells(count) {budget.charge("maxMaterializedCells", count);}}});
    return storeDomainData(details, budget);
  }
  return eligibilityOnly ? false : failure("missingPivotTable");
}

function failure(code: "notValueCell" | "missingPivotTable", pivotTableId?: string) {
  return storeDomainData<PivotDrillThroughResult>({ok: false, error: {code,
    message: "Show Details requires a published PivotTable value cell.", ...(pivotTableId ? {pivotTableId} : {})}});
}

/** Charge the owned tree before detaching it for the domain query. */
function reserveRestore(value: unknown, budget: CalculationBudget): void {
  budget.charge("maxExpressionSteps", 1);
  if (value === null || typeof value !== "object") return;
  for (const key in value) {
    if (!Object.hasOwn(value, key)) continue;
    budget.charge("maxMaterializedCells", 1);
    reserveRestore((value as Record<string, unknown>)[key], budget);
  }
}
