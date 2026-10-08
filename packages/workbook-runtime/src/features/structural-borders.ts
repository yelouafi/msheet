import type { BorderEdge } from "@msheet/core/types";
import { createBorderEdgeKey, getOwnerCellForBorderEdge, parseBorderEdgeKey } from "@msheet/core/borders";
import type { AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Project each edge contribution by its owning cell. Insertion can split a
 * shared edge; deletion can reunite distant sides without changing precedence. */
export function prepareStructuralBorders(current: Readonly<Record<string, Immutable<BorderEdge>>>,
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget) {
  if (axis !== "row" && axis !== "col") throw new TypeError("Invalid worksheet axis.");
  return prepareBorderOwnerPositions(current, cell => {
    const destination = splice.mapIndex(cell[axis]);
    return destination === null ? null : {...cell, [axis]: destination};
  }, budget);
}

/** Shared cell-owned border projection. The caller decides which cells move
 * and whether removal is legal; contribution order never changes here. */
export function prepareBorderOwnerPositions(current: Readonly<Record<string, Immutable<BorderEdge>>>,
  project: (cell: {readonly row: number; readonly col: number}) => {readonly row: number; readonly col: number} | null,
  budget: CalculationBudget) {
  const next: Record<string, Immutable<BorderEdge>> = Object.create(null);
  for (const key in current) {
    if (!Object.hasOwn(current, key)) continue;
    budget.charge("maxCellReads", 1);
    const edge = parseBorderEdgeKey(key);
    if (!edge || ![edge.line, edge.offset].every(n => Number.isSafeInteger(n) && n >= 0)
      || createBorderEdgeKey(edge.axis, edge.line, edge.offset) !== key) throw new TypeError("Invalid structural border key.");
    for (const owner of ["start", "end"] as const) {
      const contribution = current[key][owner];
      if (!contribution) continue;
      const cell = getOwnerCellForBorderEdge(edge, owner);
      if (!cell) throw new TypeError("Structural border has no owning cell.");
      const destination = project(cell);
      if (destination === null) continue;
      const {row, col} = destination;
      const target = edge.axis === "horizontal"
        ? createBorderEdgeKey(edge.axis, row + (owner === "start" ? 1 : 0), col)
        : createBorderEdgeKey(edge.axis, col + (owner === "start" ? 1 : 0), row);
      if (next[target]?.[owner]) throw new TypeError("Structural border owners collide.");
      budget.charge("maxMaterializedCells", 1);
      next[target] = ownData({...next[target], [owner]: contribution});
    }
  }
  return equalData(current, next) ? current : ownData(next);
}
