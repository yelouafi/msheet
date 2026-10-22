import {chartSourceLineIdentity} from "../chart-series-source";
import type { ChartRangeReference, SheetObject } from "../model/chart";
import type { ChartCellReference } from "@msheet/core/types";
import type { CellShift } from "../internal/cell-shift";
import type { Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";
import {validateCellShiftRectangularReference} from "./cell-shift-rectangular-reference";
import { prepareChartReferenceProjection } from "./chart-reference-projection";

export function prepareCellShiftChartReferences(current: Readonly<Record<string, Immutable<SheetObject>>>,
  sheetId: string, shift: CellShift, budget: CalculationBudget) {
  const range = <T extends Immutable<ChartRangeReference>>(source: T | undefined): (Omit<T, "range" | "areas"> & Immutable<ChartRangeReference>) | undefined => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    if (!source.areas) {
      validateCellShiftRectangularReference(source.range!, shift);
      if (shift.kind === "insert" && shift.affects(source.range!)
        && Math.max(source.range!.start[shift.axis], source.range!.end[shift.axis]) >= shift.size - shift.count)
        throw new TypeError("Cell insertion would discard a chart range reference.");
      const projected = shift.mapRange(source.range!);
      return !projected ? undefined : equalData(projected, source.range) ? source : {...source, range: projected};
    }
    const mapped = [];
    for (const area of source.areas) {
      budget.charge("maxCellReads", 1);
      if (shift.kind === "insert" && shift.affects(area)
        && Math.max(area.start[shift.axis], area.end[shift.axis]) >= shift.size - shift.count)
        throw new TypeError("Cell insertion would discard a chart range reference.");
      validateCellShiftRectangularReference(area, shift);
      const projected = shift.mapRange(area);
      if (projected) {budget.charge("maxMaterializedCells", 1); mapped.push(projected);}
    }
    const areas = unionRuleRanges(mapped, budget);
    if (!areas.length) return undefined;
    const {range: _range, areas: _areas, ...rest} = source;
    const next = areas.length === 1 ? {...rest, range: areas[0]} : {...rest, areas};
    return equalData(next, source) ? source : next;
  };
  const cell = (source: Immutable<ChartCellReference> | undefined) => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    const projected = shift.mapCoordinate(source.cell);
    if (!projected && shift.kind === "insert") throw new TypeError("Cell insertion would discard a chart cell reference.");
    return !projected ? undefined : equalData(projected, source.cell) ? source : {...source, cell: projected};
  };
  const reanchorLine = (source: Immutable<ChartRangeReference>, orientation: "rows" | "columns" | undefined) => {
    if (source.sheetId !== sheetId || shift.kind !== "delete") return undefined;
    if (!orientation) return undefined;
    const identity = chartSourceLineIdentity(source, orientation);
    if (!identity) return undefined;
    if (identity.axis === shift.axis) return undefined;
    const point = {row: 0, col: 0, [identity.axis]: identity.coordinate, [shift.axis]: Math.min(shift.index, shift.size - 1)};
    return {sheetId: source.sheetId, range: {start: point, end: point}};
  };
  return prepareChartReferenceProjection(current, {range, cell, reanchorLine}, budget);
}
