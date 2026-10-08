import type { BorderEdge, BorderStyle } from "@msheet/core/types";
import { createBorderStyle, createBorderEdgeKey, getCellBorderEdgeRef, getBorderEdgeOwnerForSide, type BorderSide } from "@msheet/core/borders";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

export interface CellBorderWrite {readonly row: number; readonly col: number; readonly side: BorderSide; readonly style: Partial<BorderStyle> | null}

/** One sheet's canonical shared-edge contributions. Write precedence is explicit
 * restorable allocator data, never a feature-local mutable counter. */
export function prepareCellBorders(current: Readonly<Record<string, Immutable<BorderEdge>>>, writes: Iterable<CellBorderWrite>, nextOrder: number, budget: CalculationBudget) {
  const pending = new Map<string, {key: string; owner: "start" | "end"; row: number; col: number; style: BorderStyle | null}>();
  for (const write of writes) {
    budget.charge("maxMaterializedCells", 1);
    if (!write || ![write.row, write.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)
      || !["top", "right", "bottom", "left"].includes(write.side)) throw new TypeError("Invalid cell border coordinate or side.");
    let style: BorderStyle | null = null;
    if (write.style !== null) {
      const input = write.style;
      if (!input || typeof input !== "object" || Array.isArray(input) || Object.keys(input).some(key => !["color", "width", "lineStyle"].includes(key))
        || (input.color !== undefined && !normalizeDocumentColor(input.color))
        || (input.width !== undefined && (typeof input.width !== "number" || !Number.isFinite(input.width)))
        || (input.lineStyle !== undefined && !["solid", "dotted", "dashed", "double"].includes(input.lineStyle))) throw new TypeError("Invalid border style.");
      style = createBorderStyle({...input, ...(input.color === undefined ? {} : {color: normalizeDocumentColor(input.color)})});
    }
    const edge = getCellBorderEdgeRef(write.row, write.col, write.side), owner = getBorderEdgeOwnerForSide(write.side);
    const key = createBorderEdgeKey(edge.axis, edge.line, edge.offset), token = `${key}:${owner}`;
    pending.delete(token); pending.set(token, {key, owner, row: write.row, col: write.col, style});
  }
  const edges = {...current};
  let changed = false, requiredRows = 0, requiredCols = 0;
  for (const {key, owner, row, col, style} of pending.values()) {
    const edge = edges[key] ?? {}, previous = edge[owner], other = edge[owner === "start" ? "end" : "start"];
    if (!style && !previous) continue;
    if (style && previous && equalData(style, previous.style) && (!other || previous.order > other.order)) continue;
    const next = {...edge};
    if (style) {
      if (!Number.isSafeInteger(nextOrder) || nextOrder < 0 || !Number.isSafeInteger(nextOrder + 1)) throw new RangeError("Border write-order space exhausted.");
      next[owner] = ownData({style, order: nextOrder++});
      requiredRows = Math.max(requiredRows, row + 1); requiredCols = Math.max(requiredCols, col + 1);
    } else delete next[owner];
    if (next.start || next.end) edges[key] = ownData(next); else delete edges[key];
    changed = true;
  }
  return {edges: changed ? ownData(edges) : current, nextOrder, requiredRows, requiredCols};
}
