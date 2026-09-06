import type { CellCoord, SelectionRange } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";

/** Retained generated ownership on the structural transform's target sheet. */
export interface GeneratedReferenceRegion {
  readonly id: string;
  readonly range: Immutable<SelectionRange>;
  readonly destination: Immutable<CellCoord>;
}
