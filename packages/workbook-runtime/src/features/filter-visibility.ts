import type { CellData } from "@msheet/core/types";
import { readCandidateDomainCell } from "./candidate-cell";
import type { SpreadsheetTable, WorksheetFilterCriterion } from "@msheet/core/types";
import { matchesWorksheetFilterCriterion } from "@msheet/core/worksheet-filters";
import { normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import { getSpreadsheetTableCellStyle, resolveSpreadsheetTableCellFormat } from "@msheet/core/table-cell-style";
import type { AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellStore } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";

/** Derive visibility from candidate values. Only criterion cells are read;
 * dense excluded-row output and every inspected row consume command budget. */
export function prepareFilterVisibility(...args: Parameters<typeof planFilterVisibility>): Readonly<Record<number, boolean>> {
  const plan = planFilterVisibility(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** The same derivation as a resumable plan: it yields every 1,024 inspected rows
 * so cooperative loading stays responsive over very tall filtered ranges. */
export function* planFilterVisibility(input: {
  readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "cells" | "filters">>;
  readonly tables: readonly Immutable<SpreadsheetTable>[];
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
  readonly previous: Readonly<Record<number, boolean>>;
  /** Read-only composition bound to the current private candidate. */
  readonly readEffectiveFormat?: (row: number, col: number) => Immutable<NonNullable<CellData["format"]>> | undefined;
}, budget: CalculationBudget): Generator<void, Readonly<Record<number, boolean>>, unknown> {
  const regions: {top: number; bottom: number; left: number; right: number; criteria: Readonly<Record<number, Immutable<WorksheetFilterCriterion>>>}[] = [];
  const localTables: Immutable<SpreadsheetTable>[] = [];
  for (const range of Object.values(input.sheet.filters ?? {})) {
    budget.charge("maxDependencyEdges", 1);
    const bounds = normalizeBounds(range.range);
    regions.push({top: bounds.topLeft.row + (range.hasHeaders ? 1 : 0), bottom: bounds.bottomRight.row - (range.hasTotals ? 1 : 0), left: bounds.topLeft.col, right: bounds.bottomRight.col, criteria: range.criteria});
  }
  for (const table of input.tables) {
    budget.charge("maxDependencyEdges", 1);
    if (table.sheetId !== input.sheet.id) continue;
    localTables.push(table);
    if (table.style?.showHeaderRow === false || !table.filter) continue;
    const bounds = getSpreadsheetTableDataBodyBounds(detachData<SpreadsheetTable>(table));
    if (bounds) regions.push({top: bounds.topLeft.row, bottom: bounds.bottomRight.row, left: bounds.topLeft.col, right: bounds.bottomRight.col, criteria: table.filter.criteria});
  }
  const filtered: Record<number, boolean> = Object.create(null);
  let inspected = 0;
  for (const region of regions) {
    const criteria = Object.entries(region.criteria).map(([col, criterion]) => [Number(col), detachData<WorksheetFilterCriterion>(criterion)] as const)
      .filter(([col]) => Number.isSafeInteger(col) && col >= region.left && col <= region.right);
    if (!criteria.length || region.top > region.bottom) continue;
    for (let row = region.top; row <= region.bottom; row++) {
      if (++inspected % 1024 === 0) yield;
      budget.charge("maxCellReads", 1);
      if (filtered[row]) continue;
      for (const [col, criterion] of criteria) {
        budget.charge("maxDependencyEdges", criterion.type === "oneOf" ? criterion.values.length : criterion.type === "compound" ? 2 : 1);
        const base = readCandidateDomainCell({cells: input.sheet.cells, calculated: input.calculated, generated: input.generated}, row, col, budget);
        let format = base?.format;
        if (criterion.type === "color" || criterion.type === "compound" && criterion.criteria.some(item => item.type === "color")) {
          // Color criteria observe table defaults beneath authored colors, just
          // as conversion materialization does. Never persist derived formats.
          if (input.readEffectiveFormat) {
            const effective = input.readEffectiveFormat(row, col);
            format = effective ? detachData<NonNullable<CellData["format"]>>(effective) : undefined;
          } else {
            budget.charge("maxCellReads", localTables.length);
            format = resolveSpreadsheetTableCellFormat(format, getSpreadsheetTableCellStyle(localTables, {row, col})).format;
          }
        }
        const cell: CellData = {...(base ?? {input: "", value: null}), ...(format ? {format} : {})};
        if (!matchesWorksheetFilterCriterion(cell, criterion)) {
          budget.charge("maxMaterializedCells", 1);
          filtered[row] = true; break;
        }
      }
    }
  }
  return equalData(filtered, input.previous) ? input.previous : ownData(filtered);
}
