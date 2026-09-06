import type { BorderContribution, BorderEdge, BorderLineStyle } from "@msheet/core/types";
import { createBorderEdgeKey, getOwnerCellForBorderEdge, parseBorderEdgeKey } from "@msheet/core/borders";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord } from "../model/document-record";

/** Preserve both shared-edge owners and their precedence. Return an allocator
 * lower bound so document assembly can combine it across all worksheets. */
export function decodeDocumentBorders(input: unknown, grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  if (![grid.rows, grid.cols].every(value => Number.isSafeInteger(value) && value > 0)) throw new TypeError("Invalid document border grid.");
  if (!input || typeof input !== "object" || Array.isArray(input)
    || ![null, Object.prototype].includes(Object.getPrototypeOf(input))) throw new TypeError("Expected a document border map.");
  const descriptors = Object.getOwnPropertyDescriptors(input), keys = Reflect.ownKeys(descriptors);
  budget.charge("maxMaterializedCells", keys.length);
  const edges: Record<string, BorderEdge> = Object.create(null);
  let nextOrder = 1;
  for (const key of keys) {
    if (typeof key !== "string" || !("value" in descriptors[key])) throw new TypeError("Invalid document border field.");
    const ref = parseBorderEdgeKey(key);
    if (!ref || ![ref.line, ref.offset].every(value => Number.isSafeInteger(value) && value >= 0)
      || createBorderEdgeKey(ref.axis, ref.line, ref.offset) !== key
      || ref.line > (ref.axis === "horizontal" ? grid.rows : grid.cols)
      || ref.offset >= (ref.axis === "horizontal" ? grid.cols : grid.rows)) throw new TypeError("Invalid document border key.");
    const source = readDocumentRecord(descriptors[key].value, ["start", "end"]), edge: BorderEdge = {};
    for (const owner of ["start", "end"] as const) {
      if (source[owner] === undefined) continue;
      budget.charge("maxMaterializedCells", 1);
      const coord = getOwnerCellForBorderEdge(ref, owner);
      if (!coord || coord.row >= grid.rows || coord.col >= grid.cols) throw new TypeError("Document border contribution has no in-grid owner.");
      const contribution = readDocumentRecord(source[owner], ["style", "order"]);
      if (typeof contribution.order !== "number" || !Number.isSafeInteger(contribution.order)
        || contribution.order < 0 || contribution.order >= Number.MAX_SAFE_INTEGER) throw new TypeError("Invalid document border precedence.");
      const style = readDocumentRecord(contribution.style, ["color", "width", "lineStyle"]);
      const color = typeof style.color === "string" ? normalizeDocumentColor(style.color) : null;
      if (!color || typeof style.width !== "number" || !Number.isFinite(style.width) || style.width <= 0 || style.width > Number.MAX_SAFE_INTEGER
        || !["solid", "dotted", "dashed", "double"].includes(style.lineStyle as string)) throw new TypeError("Invalid document border style.");
      const decoded: BorderContribution = {style: {color, width: style.width, lineStyle: style.lineStyle as BorderLineStyle}, order: contribution.order};
      edge[owner] = decoded;
      nextOrder = Math.max(nextOrder, contribution.order + 1);
    }
    if (!edge.start && !edge.end) throw new TypeError("Document border edge has no contributions.");
    edges[key] = edge;
  }
  return ownData({edges, nextOrder});
}
