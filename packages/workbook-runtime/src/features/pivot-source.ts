import {readEffectiveAuthoredFormat} from "./authored-format-base";
import type { CellData } from "@msheet/core/types";
import { readCandidateDomainCell } from "./candidate-cell";
import { normalizeBounds } from "@msheet/core/bounds";
import type { SpreadsheetTable } from "@msheet/core/types";
import { resolvePivotSource, resolvePivotRegionSource, PivotSourceResolutionError } from "@msheet/pivot";
import type { CellStore } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import type { Immutable } from "../internal/owned-data";
import { CalculationLimitError, type CalculationBudget } from "../model/calculation-limits";
import { storeDomainData } from "../model/domain-data";
import type { AuthoredSheet, CalculatedCell, PivotSource } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";

/** Capture one source from a candidate's authored cells and completed formula
 * projection. All reads are scoped to this sheet; no live workbook access is
 * possible during subsequent Pivot computation. */
export function preparePivotSource(input: {
  readonly source: Immutable<PivotSource>;
  readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "gridRows" | "gridCols" | "cells" | "rowFormats" | "columnFormats">> | undefined;
  readonly calculatedCells: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
  readonly table?: Immutable<SpreadsheetTable>;
  readonly budget: CalculationBudget;
}) {
  const {source, sheet, budget} = input;
  const table = input.table?.id === (source.kind === "table" ? source.tableId : undefined) ? input.table : undefined;
  if (source.kind === "table" && !table) throw new PivotSourceResolutionError("missingTable", "The Pivot source table does not exist.", source.id);
  const sheetId = source.kind !== "table" ? source.sheetId : table!.sheetId;
  if (!sheet || sheet.id !== sheetId) throw new PivotSourceResolutionError("missingSheet", "The Pivot source sheet does not exist.", source.id);
  const sourceRange = source.kind === "range" ? source.range : source.kind === "region" ? source.dataRange : table!.range;
  const bounds = sourceRange ? normalizeBounds(sourceRange) : null;
  if (bounds && (![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || bounds.bottomRight.row >= sheet.gridRows || bounds.bottomRight.col >= sheet.gridCols)) {
    throw new PivotSourceResolutionError("invalidRange", "The Pivot source is outside its sheet grid.", source.id);
  }
  const area = bounds ? (bounds.bottomRight.row - bounds.topLeft.row + 1) * (bounds.bottomRight.col - bounds.topLeft.col + 1) : 0;
  if (!Number.isSafeInteger(area)) throw new CalculationLimitError("maxMaterializedCells");
  // Reserve before the domain resolver allocates row indexes or record arrays.
  // Cell reads are charged separately, including type/format inference passes.
  budget.charge("maxMaterializedCells", area);
  const readCell = (id: string, row: number, col: number): CellData | undefined => {
    if (id !== sheet.id) throw new Error("Pivot source attempted a read outside its captured sheet.");
    const cell = readCandidateDomainCell({cells: sheet.cells, calculated: input.calculatedCells, generated: input.generated}, row, col, budget);
    return cell ? {...cell, format: readEffectiveAuthoredFormat(sheet, row, col, cell)} : undefined;
  };
  if (source.kind === "region") {
    budget.charge("maxMaterializedCells", source.fields.length);
    return storeDomainData(resolvePivotRegionSource(detachData<Extract<PivotSource, {kind: "region"}>>(source), {grid: {rows: sheet.gridRows, cols: sheet.gridCols}, hasSheet: id => id === sheet.id, getCellData: readCell}));
  }
  return storeDomainData(resolvePivotSource(detachData<Exclude<PivotSource, {kind: "region"}>>(source), {
    grid: {rows: sheet.gridRows, cols: sheet.gridCols},
    hasSheet: id => id === sheet.id,
    getTable: id => table && id === table.id ? detachData<SpreadsheetTable>(table) : undefined,
    getCellData: readCell,
  }));
}
