import { normalizeBounds } from "@msheet/core/bounds";
import type { SpreadsheetTable } from "@msheet/core/types";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredSheet, CalculatedCell, PivotSource } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";

export interface PivotSourceInputs {
  readonly source: Immutable<PivotSource>;
  readonly table?: Immutable<SpreadsheetTable>;
  readonly sheet?: Immutable<Pick<AuthoredSheet, "cells" | "gridRows" | "gridCols">>;
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
}

/** Observe source inputs independently of header/definition validity. An invalid
 * manual source is still editable and must acquire a new source revision. */
export function pivotSourceInputsChanged(before: PivotSourceInputs, after: PivotSourceInputs, budget: CalculationBudget): boolean {
  const {revision: _before, refreshPolicy: _beforePolicy, ...oldSource} = before.source;
  const {revision: _after, refreshPolicy: _afterPolicy, ...newSource} = after.source;
  if (!equalData(oldSource, newSource) || !equalData(before.table, after.table)) return true;
  if (!before.sheet || !after.sheet) return before.sheet !== after.sheet;
  const range = after.source.kind === "range" ? after.source.range : after.source.kind === "region" ? after.source.dataRange : after.table?.range;
  if (!range) return false;
  const bounds = normalizeBounds(range);
  const inside = (input: PivotSourceInputs) => bounds.bottomRight.row < input.sheet!.gridRows && bounds.bottomRight.col < input.sheet!.gridCols;
  if (inside(before) !== inside(after)) return true;
  function* entries<T>(store: CellStore<T>) {
    for (const [row, col, value] of storedCellsInRange<T>(store, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
      budget.charge("maxCellReads", 1);
      yield [row, col, value] as const;
    }
  }
  function changed<T>(oldCells: CellStore<T>, newCells: CellStore<T>): boolean {
    if (oldCells === newCells) return false;
    const left = entries(oldCells), right = entries(newCells);
    for (;;) {
      const a = left.next(), b = right.next();
      if (a.done || b.done) return a.done !== b.done;
      if (!equalData(a.value, b.value)) return true;
    }
  }
  if (changed(before.sheet.cells, after.sheet.cells) || changed(before.calculated, after.calculated)
    || changed(before.generated?.cells ?? null, after.generated?.cells ?? null)) return true;
  const coverage = (generated: PivotSourceInputs["generated"]) => (generated?.regions ?? []).flatMap(region => {
    budget.charge("maxDependencyEdges", 1);
    const other = normalizeBounds(region.range);
    const top = Math.max(bounds.topLeft.row, other.topLeft.row), left = Math.max(bounds.topLeft.col, other.topLeft.col);
    const bottom = Math.min(bounds.bottomRight.row, other.bottomRight.row), right = Math.min(bounds.bottomRight.col, other.bottomRight.col);
    return top <= bottom && left <= right ? [[top, left, bottom, right]] : [];
  });
  return !equalData(coverage(before.generated), coverage(after.generated));
}
