import type { SelectionRange } from "@msheet/core/types";

/** Exact cell membership on one worksheet, independent of a consumer's traversal
 * order. Areas are normalized, disjoint rectangles; there is no bounding-box
 * fallback. A completely removed reference is represented by null by transforms. */
export interface AreaReference {
  readonly sheetId: string;
  readonly areas: readonly SelectionRange[];
}
