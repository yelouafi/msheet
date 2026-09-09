import {getOwnerCellForBorderEdge, parseBorderEdgeKey} from "@msheet/core/borders";
import {NativeWorkbookFormatError} from "./native-envelope";

/** Input has already crossed ownData. Keep raw styles intact for the runtime's
 * strict validation; migration only assigns legacy shared edges to live cells. */
export function mapLegacyNativeBorders(input: unknown, grid: {rows: number; cols: number}): unknown {
  if (!input || typeof input !== "object" || Array.isArray(input)) return input;
  const edges: Record<string, unknown> = Object.create(null);
  for (const [key, edge] of Object.entries(input)) {
    if (!edge || typeof edge !== "object" || Array.isArray(edge)
      || !["color", "width", "lineStyle"].some(field => Object.hasOwn(edge, field))) {
      edges[key] = edge; continue;
    }
    const ref = parseBorderEdgeKey(key);
    if (!ref) throw new NativeWorkbookFormatError("invalid-document", "Invalid legacy border key.");
    const mapped: Record<string, unknown> = {};
    for (const owner of ["start", "end"] as const) {
      const cell = getOwnerCellForBorderEdge(ref, owner);
      if (cell && cell.row >= 0 && cell.col >= 0 && cell.row < grid.rows && cell.col < grid.cols)
        mapped[owner] = {style: edge, order: 0};
    }
    edges[key] = mapped;
  }
  return edges;
}
