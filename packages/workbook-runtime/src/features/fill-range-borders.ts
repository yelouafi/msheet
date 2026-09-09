import {createBorderEdgeKey, parseBorderEdgeKey} from "@msheet/core/borders";
import {isCoordInBounds} from "@msheet/core/bounds";
import type {BorderContribution, BorderEdge, CellCoord} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {FillRangeGeometry} from "./fill-range-geometry";

/** Cell-owned border fill, using the original source edge throughout. Series
 * callers supply their successful-target membership so skipped cells retain borders. */
export function fillRangeBorders(edges: Readonly<Record<string, Immutable<BorderEdge>>>, geometry: Immutable<FillRangeGeometry>,
  nextOrder: number, budget: CalculationBudget, accepts: (coord: Readonly<CellCoord>) => boolean = () => true) {
  if (!Number.isSafeInteger(nextOrder) || nextOrder < 0) throw new TypeError("Invalid border fill order cursor.");
  const target = geometry.target;
  if (!target) return {edges, nextOrder};
  const next: Record<string, Immutable<BorderEdge>> = {};
  const copied: {key: string; owner: "start" | "end"; contribution: Immutable<BorderContribution>}[] = [];
  for (const key in edges) if (Object.hasOwn(edges, key)) {
    budget.charge("maxMaterializedCells", 1); next[key] = edges[key];
  }
  for (const key in edges) if (Object.hasOwn(edges, key)) {
    budget.charge("maxCellReads", 1);
    const parsed = parseBorderEdgeKey(key);
    if (!parsed || ![parsed.line, parsed.offset].every(value => Number.isSafeInteger(value) && value >= 0)
      || createBorderEdgeKey(parsed.axis, parsed.line, parsed.offset) !== key) throw new TypeError("Invalid canonical border edge.");
    for (const owner of ["start", "end"] as const) {
      const contribution = edges[key][owner]; if (!contribution) continue;
      const coord = {row: parsed.axis === "horizontal" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset,
        col: parsed.axis === "vertical" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset};
      if (isCoordInBounds(target, coord) && accepts(coord)) {
        budget.charge("maxMaterializedCells", 1);
        const value = {...next[key]}; delete value[owner];
        if (value.start || value.end) next[key] = ownData(value); else delete next[key];
      }
      if (!isCoordInBounds(geometry.source, coord)) continue;
      if (!Number.isSafeInteger(contribution.order) || contribution.order < 0) throw new TypeError("Invalid filled border order.");
      const period = geometry.repeating ? geometry.source.bottomRight[geometry.axis] - geometry.source.topLeft[geometry.axis] + 1 : 1;
      const first = target.topLeft[geometry.axis] + ((coord[geometry.axis] - target.topLeft[geometry.axis]) % period + period) % period;
      for (let index = first; index <= target.bottomRight[geometry.axis]; index += period) {
        budget.charge("maxCellReads", 1);
        const destination = {...coord, [geometry.axis]: index};
        if (!accepts(destination)) continue;
        budget.charge("maxMaterializedCells", 1);
        const targetKey = parsed.axis === "horizontal"
          ? createBorderEdgeKey(parsed.axis, destination.row + (owner === "start" ? 1 : 0), destination.col)
          : createBorderEdgeKey(parsed.axis, destination.col + (owner === "start" ? 1 : 0), destination.row);
        copied.push({key: targetKey, owner, contribution});
      }
    }
  }
  // Clear all old destination contributions before adding new ones, including
  // contributions sharing an edge with the retained source or an outside cell.
  budget.charge("maxExpressionSteps", copied.length * Math.ceil(Math.log2(copied.length + 1)));
  copied.sort((a, b) => a.contribution.order - b.contribution.order);
  let previousOrder: number | undefined, assigned = 0;
  for (const {key, owner, contribution} of copied) {
    if (previousOrder !== contribution.order) {
      if (!Number.isSafeInteger(nextOrder + 1)) throw new RangeError("Border fill order space exhausted.");
      assigned = nextOrder++; previousOrder = contribution.order;
    }
    budget.charge("maxMaterializedCells", 1);
    next[key] = ownData({...next[key], [owner]: {...contribution, order: assigned}});
  }
  return {edges: equalData(edges, next) ? edges : ownData(next), nextOrder};
}
