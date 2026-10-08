import type { BorderContribution, BorderEdge } from "@msheet/core/types";
import type { RectBounds } from "@msheet/core/bounds";
import { createBorderEdgeKey, parseBorderEdgeKey, type BorderEdgeOwner } from "@msheet/core/borders";
import { prepareRowDestinations } from "../internal/row-permutation";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Move each cell-owned edge contribution from the original sparse edge map.
 * Adjacent outside owners and contribution precedence remain unchanged. */
export function prepareRowBorderPermutation(current: Readonly<Record<string, Immutable<BorderEdge>>>, bounds: Immutable<RectBounds>,
  sourceRows: readonly number[], budget: CalculationBudget) {
  const destinations = prepareRowDestinations(bounds, sourceRows, budget);
  if (sourceRows.every((row, index) => row === bounds.topLeft.row + index)) return current;
  const moves: {from: string; to: string; owner: BorderEdgeOwner; contribution: Immutable<BorderContribution>}[] = [];
  for (const [key, value] of Object.entries(current)) {
    budget.charge("maxCellReads", 1);
    const edge = parseBorderEdgeKey(key);
    if (!edge || ![edge.line, edge.offset].every(value => Number.isSafeInteger(value) && value >= 0)
      || createBorderEdgeKey(edge.axis, edge.line, edge.offset) !== key) throw new TypeError("Invalid canonical border edge.");
    for (const owner of ["start", "end"] as const) {
      const contribution = value[owner];
      if (!contribution) continue;
      const row = edge.axis === "horizontal" ? edge.line - (owner === "start" ? 1 : 0) : edge.offset;
      const col = edge.axis === "vertical" ? edge.line - (owner === "start" ? 1 : 0) : edge.offset;
      if (row < bounds.topLeft.row || row > bounds.bottomRight.row || col < bounds.topLeft.col || col > bounds.bottomRight.col) continue;
      const destination = destinations.get(row)!;
      if (destination === row) continue;
      budget.charge("maxMaterializedCells", 1);
      const to = edge.axis === "horizontal" ? createBorderEdgeKey(edge.axis, destination + (owner === "start" ? 1 : 0), col)
        : createBorderEdgeKey(edge.axis, edge.line, destination);
      moves.push({from: key, to, owner, contribution});
    }
  }
  if (!moves.length) return current;
  const next = {...current};
  for (const move of moves) {
    const edge = {...next[move.from]};
    delete edge[move.owner];
    if (edge.start || edge.end) next[move.from] = ownData(edge); else delete next[move.from];
  }
  for (const move of moves) next[move.to] = ownData({...next[move.to], [move.owner]: move.contribution});
  return equalData(current, next) ? current : ownData(next);
}
