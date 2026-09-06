import type { SingleWorkbookCommand } from "../commands";
import type { Immutable } from "../internal/owned-data";
import type { RectBounds } from "@msheet/core/bounds";

/** Private preparation result, not workbook state or public command feedback.
 * Coordinate transforms are the actual prepared plan, never inferred from final
 * values. Structural steps relocate or retire prior writes without adding input. */
export interface ValidationRowPermutation {
  readonly sheetId: string;
  readonly bounds: Immutable<RectBounds>;
  readonly sourceRows: readonly number[];
}
export interface ValidationStructuralSplice {
  readonly sheetId: string;
  readonly axis: "row" | "col";
  readonly kind: "insert" | "delete";
  readonly size: number;
  readonly index: number;
  readonly count: number;
}
export type ValidationStep = {
  readonly structuralSplice: Immutable<ValidationStructuralSplice>;
  readonly command?: never;
  readonly rowPermutation?: never;
} | {
  readonly structuralSplice?: never;
  readonly command: Immutable<SingleWorkbookCommand>;
  readonly rowPermutation?: Immutable<ValidationRowPermutation>;
};
