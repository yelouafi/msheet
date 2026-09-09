import {createBorderEdgeKey, getCellBorderEdgeRef, getBorderEdgeOwnerForSide, type BorderSide} from "@msheet/core/borders";
import type {BorderContribution, BorderEdge} from "@msheet/core/types";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {PasteSpecialTransfer} from "./paste-special-transfers";
const sides: readonly BorderSide[] = ["top", "right", "bottom", "left"];
const transposed: Record<BorderSide, BorderSide> = {top: "left", right: "bottom", bottom: "right", left: "top"};

/** Clear only selected owners, then copy all contributions in source precedence
 * order. Neighbor contributions survive even when the copied border covers them. */
export function preparePasteSpecialBorders(current: Readonly<Record<string, Immutable<BorderEdge>>>,
  transfers: readonly PasteSpecialTransfer[], transpose: boolean, nextOrder: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(nextOrder) || nextOrder < 0) throw new TypeError("Invalid Paste Special border cursor.");
  const next: Record<string, Immutable<BorderEdge>> = {};
  for (const key in current) if (Object.hasOwn(current, key)) {budget.charge("maxMaterializedCells", 1); next[key] = current[key];}
  const copied: {key: string; owner: "start" | "end"; contribution: Immutable<BorderContribution>}[] = [];
  for (const transfer of transfers) {
    for (let row = transfer.range.start.row; row <= transfer.range.end.row; row++) {
      for (let col = transfer.range.start.col; col <= transfer.range.end.col; col++) {
        const target = {row: transfer.targetStart.row + row - transfer.range.start.row, col: transfer.targetStart.col + col - transfer.range.start.col};
        for (const side of sides) {
          budget.charge("maxCellReads", 2);
          const from = getCellBorderEdgeRef(row, col, side), owner = getBorderEdgeOwnerForSide(side);
          const contribution = transfer.source.sheet.borderEdges[createBorderEdgeKey(from.axis, from.line, from.offset)]?.[owner];
          const targetSide = transpose ? transposed[side] : side, targetOwner = getBorderEdgeOwnerForSide(targetSide);
          const to = getCellBorderEdgeRef(target.row, target.col, targetSide), key = createBorderEdgeKey(to.axis, to.line, to.offset);
          if (next[key]?.[targetOwner]) {
            budget.charge("maxMaterializedCells", 1);
            const edge = {...next[key]}; delete edge[targetOwner];
            if (edge.start || edge.end) next[key] = ownData(edge); else delete next[key];
          }
          if (contribution) {
            if (!Number.isSafeInteger(contribution.order) || contribution.order < 0) throw new TypeError("Invalid copied border order.");
            budget.charge("maxMaterializedCells", 1); copied.push({key, owner: targetOwner, contribution});
          }
        }
      }
    }
  }
  budget.charge("maxExpressionSteps", copied.length * Math.ceil(Math.log2(copied.length + 1)));
  copied.sort((a, b) => a.contribution.order - b.contribution.order);
  let previous: number | undefined, assigned = 0;
  for (const {key, owner, contribution} of copied) {
    if (previous !== contribution.order) {
      if (!Number.isSafeInteger(nextOrder + 1)) throw new RangeError("Paste Special border identity space exhausted.");
      assigned = nextOrder++; previous = contribution.order;
    }
    budget.charge("maxMaterializedCells", 1); next[key] = ownData({...next[key], [owner]: {...contribution, order: assigned}});
  }
  return {edges: equalData(current, next) ? current : ownData(next), nextOrder};
}
