import {chartSourceLineIdentity} from "../chart-series-source";
import { prepareChartReferenceProjection } from "./chart-reference-projection";
import type { ChartRangeReference, SheetObject } from "../model/chart";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { projectStructuralAreaReference } from "./structural-area-reference";
import type { ChartCellReference } from "@msheet/core/types";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import type { Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Explicit chart references only; table/name/Pivot identities have separate
 * lifecycle owners. This does not move chart anchors or recapture chart data. */
export function prepareStructuralChartReferences(current: Readonly<Record<string, Immutable<SheetObject>>>,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const reference = referenceAxisSplice(splice, axis);
  const range = <T extends Immutable<ChartRangeReference>>(source: T | undefined): (Omit<T, "range" | "areas"> & Immutable<ChartRangeReference>) | undefined => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    if (source.areas !== undefined || generatedRegions?.length) {
      const projected = projectStructuralAreaReference({sheetId: source.sheetId, areas: source.areas ?? [source.range!]},
        sheetId, axis, splice, generatedRegions ?? [], budget);
      if (!projected) return undefined;
      const {range: _range, areas: _areas, ...rest} = source;
      const next = projected.areas.length === 1 ? {...rest, range: projected.areas[0]} : {...rest, areas: projected.areas};
      return equalData(next, source) ? source : next;
    }
    const projected = projectStructuralRange(source.range!, axis, reference, "reference");
    return projected === null ? undefined : projected === source.range ? source : {...source, range: projected};
  };
  const cell = (source: Immutable<ChartCellReference> | undefined) => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    if (generatedRegions?.length) {
      const reference = projectStructuralAreaReference({sheetId: source.sheetId, areas: [{start: source.cell, end: source.cell}]},
        sheetId, axis, splice, generatedRegions, budget);
      if (!reference) return undefined;
      const areas = reference.areas;
      if (areas.length !== 1 || !equalData(areas[0].start, areas[0].end))
        throw new TypeError("A chart cell reference must resolve to one cell.");
      return equalData(areas[0].start, source.cell) ? source : {...source, cell: areas[0].start};
    }
    const value = source.cell[axis], projected = reference.mapReferenceInterval(value, value);
    return projected === null ? undefined : projected[0] === value ? source : {...source, cell: {...source.cell, [axis]: projected[0]}};
  };
  const reanchorLine = (source: Immutable<ChartRangeReference>, orientation: "rows" | "columns" | undefined) => {
    if (source.sheetId !== sheetId || splice.kind !== "delete") return undefined;
    if (!orientation) return undefined;
    const identity = chartSourceLineIdentity(source, orientation);
    if (!identity) return undefined;
    if (identity.axis === axis) return undefined;
    const point = {row: 0, col: 0, [identity.axis]: identity.coordinate, [axis]: Math.min(splice.index, splice.size - 1)};
    return {sheetId: source.sheetId, range: {start: point, end: point}};
  };
  return prepareChartReferenceProjection(current, {range, cell, reanchorLine}, budget);
}
