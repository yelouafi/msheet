import {createBorderEdgeKey, parseBorderEdgeKey} from "@msheet/core/borders";
import type {BorderContribution, BorderEdge, CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopyRangeGeometry} from "./copy-range-geometry";
type SheetEdges = {readonly edges: Readonly<Record<string, Immutable<BorderEdge>>>; readonly rows: number; readonly cols: number};

/** Transfer cell-owned contributions, preserving the adjacent outside owner's
 * border and the source contribution's precedence. Blank contributions clear. */
export function copyRangeBorders(source: SheetEdges, destination: SheetEdges, bounds: Immutable<RectBounds>,
  start: Readonly<CellCoord>, budget: CalculationBudget) {
  return prepareBorderCopy(source, destination, bounds, start, budget).edges;
}

/** A paste is a new border write: retain source ordering within the copied
 * edges while giving every copied contribution precedence over prior neighbors. */
export function prepareCopyRangeBorders(source: SheetEdges, destination: SheetEdges, bounds: Immutable<RectBounds>,
  start: Readonly<CellCoord>, nextOrder: number, budget: CalculationBudget) {
  if (!Number.isSafeInteger(nextOrder) || nextOrder < 0) throw new TypeError("Invalid border copy order cursor.");
  const result = prepareBorderCopy(source, destination, bounds, start, budget, nextOrder);
  return {edges: result.edges, nextOrder: result.nextOrder!};
}

function prepareBorderCopy(source: SheetEdges, destination: SheetEdges, bounds: Immutable<RectBounds>,
  start: Readonly<CellCoord>, budget: CalculationBudget, nextOrder?: number) {
  const copied: {key: string; owner: "start" | "end"; contribution: Immutable<BorderContribution>}[] = [];
  const geometry = getCopyRangeGeometry(source, destination, bounds, start);
  const next: Record<string, Immutable<BorderEdge>> = {};
  for (const key in destination.edges) if (Object.hasOwn(destination.edges, key)) {
    budget.charge("maxMaterializedCells", 1); next[key] = destination.edges[key];
  }
  const contains = (row: number, col: number, first: Readonly<CellCoord>, last: Readonly<CellCoord>) =>
    row >= first.row && row <= last.row && col >= first.col && col <= last.col;
  const visit = (sheet: SheetEdges, copying: boolean) => {
    for (const key in sheet.edges) {
      if (!Object.hasOwn(sheet.edges, key)) continue;
      const edge = sheet.edges[key];
      budget.charge("maxCellReads", 1);
      const parsed = parseBorderEdgeKey(key);
      if (!parsed || ![parsed.line, parsed.offset].every(value => Number.isSafeInteger(value) && value >= 0)
        || createBorderEdgeKey(parsed.axis, parsed.line, parsed.offset) !== key) throw new TypeError("Invalid canonical border edge.");
      for (const owner of ["start", "end"] as const) {
        const contribution = edge[owner]; if (!contribution) continue;
        const row = parsed.axis === "horizontal" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset;
        const col = parsed.axis === "vertical" ? parsed.line - (owner === "start" ? 1 : 0) : parsed.offset;
        if (!contains(row, col, copying ? geometry.from : start, copying ? geometry.through : geometry.end)) continue;
        budget.charge("maxMaterializedCells", 1);
        let targetKey = key;
        if (copying) {
          const targetRow = row + start.row - geometry.from.row, targetCol = col + start.col - geometry.from.col;
          targetKey = parsed.axis === "horizontal" ? createBorderEdgeKey(parsed.axis, targetRow + (owner === "start" ? 1 : 0), targetCol)
            : createBorderEdgeKey(parsed.axis, targetCol + (owner === "start" ? 1 : 0), targetRow);
        }
        if (copying && nextOrder !== undefined) {
          budget.charge("maxMaterializedCells", 1);
          if (!Number.isSafeInteger(contribution.order) || contribution.order < 0)
            throw new TypeError("Invalid copied border order.");
          copied.push({key: targetKey, owner, contribution});
          continue;
        }
        const value = {...next[targetKey]};
        if (copying) value[owner] = contribution; else delete value[owner];
        if (value.start || value.end) next[targetKey] = ownData(value); else delete next[targetKey];
      }
    }
  };
  visit(destination, false); visit(source, true);
  if (copied.length) {
    budget.charge("maxExpressionSteps", copied.length * Math.ceil(Math.log2(copied.length + 1)));
    copied.sort((a, b) => a.contribution.order - b.contribution.order);
    let previousOrder: number | undefined, assigned = 0;
    for (const {key, owner, contribution} of copied) {
      if (previousOrder !== contribution.order) {
        if (!Number.isSafeInteger(nextOrder! + 1)) throw new RangeError("Border copy order space exhausted.");
        assigned = nextOrder!; nextOrder = assigned + 1; previousOrder = contribution.order;
      }
      budget.charge("maxMaterializedCells", 1);
      next[key] = ownData({...next[key], [owner]: {...contribution, order: assigned}});
    }
  }
  return {edges: equalData(destination.edges, next) ? destination.edges : ownData(next), nextOrder};
}
