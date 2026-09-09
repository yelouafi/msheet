import type {PivotSourceDefinition} from "./commands";
import {preparePivotSourceDefinition} from "./features/pivot-source-definition";
import {preparePivotSource} from "./features/pivot-source";
import {PivotSourceResolutionError} from "@msheet/pivot";
import {ownData, type Immutable} from "./internal/owned-data";
import {CalculationLimitError, type CalculationBudget} from "./model/calculation-limits";
import type {WorkbookState} from "./model/workbook";

export type WorkbookPivotSourceInput = Exclude<PivotSourceDefinition, {kind: "range"}>
  | (Omit<Extract<PivotSourceDefinition, {kind: "range"}>, "fieldIds"> & {readonly fieldIds?: readonly string[]});

/** Preview a source against this captured version, using creation's resolver.
 * The private source identity never enters the workbook or the returned model. */
export function readPivotSource(state: Immutable<WorkbookState>, input: Immutable<WorkbookPivotSourceInput>, budget: CalculationBudget) {
  try {
    let normalized: Immutable<PivotSourceDefinition>;
    if (input?.kind === "range" && input.fieldIds === undefined) {
      const width = Math.abs(input.range?.end?.col - input.range?.start?.col) + 1;
      if (!Number.isSafeInteger(width) || width <= 0) return ownData({ok: false as const, code: "invalidRange", message: "Expected a valid source range."});
      budget.charge("maxMaterializedCells", width);
      normalized = {...input, fieldIds: Array.from({length: width}, (_, index) => `field-${index + 1}`)};
    } else normalized = input as Immutable<PivotSourceDefinition>;
    const prepared = preparePivotSourceDefinition("pivot-source-preview", 1, normalized);
    if (prepared.status === "rejected") return ownData({ok: false as const, code: prepared.code, message: prepared.message});
    const source = prepared.source;
    const table = source.kind === "table" && Object.hasOwn(state.document.tables, source.tableId) ? state.document.tables[source.tableId] : undefined;
    const sheetId = source.kind === "table" ? table?.sheetId : source.sheetId;
    const sheet = sheetId !== undefined && Object.hasOwn(state.document.sheets, sheetId) ? state.document.sheets[sheetId] : undefined;
    const captured = preparePivotSource({source, table, sheet,
      calculatedCells: sheet ? state.calculation.cells[sheet.id] ?? null : null,
      generated: sheet ? state.calculation.generated[sheet.id] : undefined, budget});
    const {id: _id, revision: _revision, ...definition} = source;
    return ownData({ok: true as const, source: definition, sheetId: captured.sheetId, fields: captured.fields,
      rowCount: captured.records.length, headerRow: captured.headerRow, dataRange: captured.dataRange});
  } catch (error) {
    if (error instanceof PivotSourceResolutionError || error instanceof CalculationLimitError)
      return ownData({ok: false as const, code: error instanceof CalculationLimitError ? "calculationLimit" : error.code, message: error.message});
    throw error;
  }
}
export type WorkbookPivotSourceReadModel = ReturnType<typeof readPivotSource>;
