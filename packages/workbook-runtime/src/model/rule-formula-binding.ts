import type { GeneratedReferenceRegion } from "./generated-reference-region";
import type { CellCoord, SelectionRange } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";

type Basis = {readonly formula: string; readonly anchor: Immutable<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  readonly referenceHost?: {readonly id: string; readonly name: string}; readonly target: {readonly id: string; readonly name: string}};
export interface StructuralFormulaBinding {
  readonly range: Immutable<SelectionRange>;
  readonly basis: Basis;
  readonly transforms: readonly StructuralFormulaTransform[];
}
type StructuralFormulaTransform = {
  readonly kind: "renameWorkbook";
  readonly oldName: string;
  readonly newName: string;
} | {
  readonly kind: "invalidateTableColumns";
  readonly tables: readonly {readonly sheetId: string; readonly tableName: string; readonly range: Immutable<SelectionRange>;
    readonly columnNames: readonly string[]; readonly entireTable: boolean}[];
} | {
  readonly kind: "renameTableColumns";
  readonly tables: readonly {readonly sheetId: string; readonly tableName: string; readonly range: Immutable<SelectionRange>;
    readonly renames: readonly {readonly oldColumnName: string; readonly newColumnName: string}[]}[];
} | {
  readonly kind: "renameTable";
  readonly oldName: string;
  readonly newName: string;
} | {
  readonly kind: "translate";
  readonly axis: "row" | "col";
  readonly sourceStart: number;
  readonly destinationStart: number;
} | {
  readonly kind: "deleteSheet";
  readonly sheetId: string;
  readonly sheetName: string;
  readonly tableNames?: readonly string[];
} | {
  readonly kind: "renameSheet";
  readonly sheetId: string;
  readonly oldName: string;
  readonly newName: string;
} | {
  readonly kind: "copy";
  readonly axis: "row" | "col";
  readonly sourceIndex: number;
} | {
  readonly kind: "structural";
  readonly generatedRegions?: readonly GeneratedReferenceRegion[];
  readonly sourceStart: number;
  readonly destinationStart: number;
  readonly axis: "row" | "col";
  readonly splice: {readonly kind: "insert" | "delete"; readonly size: number; readonly index: number; readonly count: number};
  readonly target: Basis["target"];
}

export interface RuleFormulaBindingSlot {
  readonly formula: string;
  readonly bindings: readonly Immutable<StructuralFormulaBinding>[];
}

export type RuleReferenceTransform = Extract<StructuralFormulaTransform, {kind: "renameWorkbook" | "renameSheet" | "deleteSheet" | "renameTable" | "renameTableColumns" | "invalidateTableColumns"}>;
