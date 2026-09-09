import type { StructuralFormulaBinding, RuleReferenceTransform } from "./rule-formula-binding";
import type { CellCoord } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { GeneratedReferenceRegion } from "./generated-reference-region";

/** One formula history shared by a Pivot scope's generated offsets. Coverage
 * belongs to the report/measure owner, not this program. */
export interface PivotFormulaProgram {
  readonly basis: {
    readonly formula: string;
    readonly formulaAnchor: Immutable<CellCoord>;
    readonly reportAnchor: Immutable<CellCoord>;
    readonly host: {readonly id: string; readonly name: string};
  };
  readonly transforms: readonly ({
    readonly kind: "structural";
    readonly axis: "row" | "col";
    readonly target: {readonly id: string; readonly name: string};
    readonly generatedRegions?: readonly GeneratedReferenceRegion[];
    readonly lane?: {readonly start: number; readonly end: number};
    readonly splice: {readonly kind: "insert" | "delete"; readonly size: number; readonly index: number; readonly count: number};
  } | {
    readonly kind: "moveReport";
    readonly host: {readonly id: string; readonly name: string};
    readonly anchor: Immutable<CellCoord>;
  } | (Extract<StructuralFormulaBinding["transforms"][number], {kind: "move"}> & {readonly relocate: false}) | RuleReferenceTransform)[];
}
