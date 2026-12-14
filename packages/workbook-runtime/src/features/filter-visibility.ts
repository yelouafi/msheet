import type { CellData, ConcreteCellFormat } from "@msheet/core/types";
import {readEffectiveAuthoredFormat} from "./authored-format-base";
import { isNumericValue } from "@msheet/core/numeric";
import { getCellTemporalKind } from "@msheet/formula";
import { readCandidateDomainCell } from "./candidate-cell";
import type { SpreadsheetTable, WorksheetFilterCriterion } from "@msheet/core/types";
import { matchesWorksheetFilterCriterion } from "@msheet/core/worksheet-filters";
import { normalizeBounds } from "@msheet/core/bounds";
import { isSpreadsheetTableHeaderRowVisible, getSpreadsheetTableDataBodyBounds } from "@msheet/core/tables";
import type { AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CellStore } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";

/** Active filter regions are shared by snapshot evaluation and clipboard capture.
 * Empty bodies and criteria outside the region do not put a sheet in filter mode. */
export function activeFilterRegions(sheet: Immutable<Pick<AuthoredSheet, "id" | "filters">>,
  tables: Iterable<Immutable<SpreadsheetTable>>, budget: CalculationBudget) {
  const regions: {top: number; bottom: number; left: number; right: number; criteria: Readonly<Record<number, Immutable<WorksheetFilterCriterion>>>}[] = [];
  for (const range of Object.values(sheet.filters ?? {})) {
    budget.charge("maxDependencyEdges", 1);
    const bounds = normalizeBounds(range.range);
    regions.push({top: bounds.topLeft.row + (range.hasHeaders ? 1 : 0), bottom: bounds.bottomRight.row - (range.hasTotals ? 1 : 0), left: bounds.topLeft.col, right: bounds.bottomRight.col, criteria: range.criteria});
  }
  for (const table of tables) {
    budget.charge("maxDependencyEdges", 1);
    if (table.sheetId !== sheet.id) continue;
    if (!isSpreadsheetTableHeaderRowVisible(table) || !table.filter) continue;
    const bounds = getSpreadsheetTableDataBodyBounds(detachData<SpreadsheetTable>(table));
    if (bounds) regions.push({top: bounds.topLeft.row, bottom: bounds.bottomRight.row, left: bounds.topLeft.col, right: bounds.bottomRight.col, criteria: table.filter.criteria});
  }
  return regions.flatMap(region => {
    const criteria = Object.entries(region.criteria).filter(([key]) => {
      budget.charge("maxExpressionSteps", 1);
      const col = Number(key);
      return Number.isSafeInteger(col) && col >= region.left && col <= region.right;
    }).map(([col, criterion]) => [Number(col), criterion] as const);
    if (!criteria.length || region.top > region.bottom) return [];
    budget.charge("maxMaterializedCells", criteria.length + 1);
    return [{...region, criteria}];
  });
}

/** Derive visibility from candidate values. Only criterion cells are read;
 * dense excluded-row output and every inspected row consume command budget. */
export function prepareFilterVisibility(...args: Parameters<typeof planFilterVisibility>): Readonly<Record<number, true>> {
  const plan = planFilterVisibility(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}

/** The same derivation as a resumable plan: it yields every 1,024 inspected rows
 * so cooperative loading stays responsive over very tall filtered ranges. */
export function* planFilterVisibility(input: {
  readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "cells" | "filters" | "rowFormats" | "columnFormats">>;
  readonly tables: readonly Immutable<SpreadsheetTable>[];
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
  readonly previous: Readonly<Record<number, true>>;
  readonly regions?: ReturnType<typeof activeFilterRegions>;
  readonly evaluation?: {
    readonly criteria: Readonly<Record<number, Immutable<WorksheetFilterCriterion>>>;
    readonly rows: readonly {readonly start: number; readonly end: number}[];
    readonly hiddenRows: Readonly<Record<number, true>>;
  };
  /** Read-only composition bound to the current private candidate. */
  readonly readEffectiveFormat: (row: number, col: number) => Immutable<ConcreteCellFormat> | undefined;
}, budget: CalculationBudget): Generator<void, Readonly<Record<number, true>>, unknown> {
  const regions = input.regions ?? activeFilterRegions(input.sheet, input.tables, budget);
  budget.charge("maxMaterializedCells", Object.keys(input.evaluation?.hiddenRows ?? {}).length);
  const filtered: Record<number, true> = {...input.evaluation?.hiddenRows};
  let inspected = 0;
  for (const region of regions) {
    const criteria = region.criteria.filter(([col]) => !input.evaluation || Object.hasOwn(input.evaluation.criteria, col)).map(([col, criterion]) => [col, detachData<WorksheetFilterCriterion>(criterion)] as const);
    const rows = input.evaluation?.rows ?? [{start: region.top, end: region.bottom}];
    for (const run of rows) for (let row = Math.max(region.top, run.start); row <= Math.min(region.bottom, run.end); row++) {
      if (++inspected % 1024 === 0) yield;
      budget.charge("maxCellReads", 1);
      if (filtered[row]) continue;
      for (const [col, criterion] of criteria) {
        budget.charge("maxDependencyEdges", criterion.type === "oneOf" ? criterion.values.length + (criterion.dateGroups?.length ?? 0) : criterion.type === "compound" ? 2 : 1);
        const base = readCandidateDomainCell({cells: input.sheet.cells, calculated: input.calculated, generated: input.generated}, row, col, budget);
        let format = base?.format;
        const needsDateFormat = criterion.type === "oneOf" && criterion.dateGroups && isNumericValue(base?.value)
          && !matchesWorksheetFilterCriterion(base, {...criterion, dateGroups: undefined});
        if (needsDateFormat) format = detachData(readEffectiveAuthoredFormat(input.sheet, row, col, base));
        if (criterion.type === "color" || criterion.type === "compound" && criterion.criteria.some(item => item.type === "color")) {
          // Color criteria observe conditional formatting.
          // Never persist derived formats.
          const effective = input.readEffectiveFormat(row, col);
          format = effective ? detachData<NonNullable<CellData["format"]>>(effective) : undefined;
        }
        const cell: CellData = {...(base ?? {input: "", value: null}), ...(format ? {format} : {})};
        if (!matchesWorksheetFilterCriterion(cell, criterion, {temporalKind: getCellTemporalKind(cell)})) {
          budget.charge("maxMaterializedCells", 1);
          filtered[row] = true; break;
        }
      }
    }
  }
  return equalData(filtered, input.previous) ? input.previous : ownData(filtered);
}
