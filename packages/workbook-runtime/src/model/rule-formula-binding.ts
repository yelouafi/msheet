import type {NameReferenceRename} from "./name-reference-rename";
import type { GeneratedReferenceRegion } from "./generated-reference-region";
import type { CellCoord, SelectionRange, SpreadsheetTable } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type {MoveFormulaNameScope} from "./move-formula-name-scope";

type Basis = {readonly formula: string; readonly anchor: Immutable<CellCoord>;
  readonly host: {readonly id: string; readonly name: string};
  readonly referenceHost?: {readonly id: string; readonly name: string}; readonly target: {readonly id: string; readonly name: string}};
export interface StructuralFormulaBinding {
  readonly range: Immutable<SelectionRange>;
  readonly basis: Basis;
  readonly transforms: readonly StructuralFormulaTransform[];
}
export interface TableRangeConversion {
  readonly kind: "convertTableToRange";
  readonly sheetName: string;
  readonly table: Immutable<Pick<SpreadsheetTable, "id" | "name" | "sheetId" | "range" | "hasHeaders" | "showTotals"> & {
    columns: Pick<SpreadsheetTable["columns"][number], "id" | "name" | "index">[];
  }>;
}

type StructuralFormulaTransform = NameReferenceRename | TableRangeConversion | {
  readonly kind: "move";
  readonly sourceRange: Immutable<SelectionRange>;
  readonly targetStart: Immutable<CellCoord>;
  readonly relocate: boolean;
  /** A local defined name keeps its reference scope when its caller moves. */
  readonly preserveReferenceHost?: boolean;
  readonly nameScope: Immutable<MoveFormulaNameScope>;
} | {
  readonly kind: "rehost";
  readonly source: Basis["host"];
  readonly target: Basis["host"];
} | {
  readonly kind: "renameWorkbook";
  readonly oldName: string;
  readonly newName: string;
  /** Captured workbook names; absent on older programs that renamed all qualifiers. */
  readonly nameKeys?: readonly string[];
} | {
  readonly kind: "invalidateTableColumns";
  readonly tables: readonly {readonly sheetId: string; readonly tableName: string; readonly range: Immutable<SelectionRange>;
    readonly columnNames: readonly string[]; readonly entireTable: boolean}[];
  /** Historical owner regions outside tables whose implicit references were
   * already invalid when a shared column reference was removed. */
  readonly implicitRanges?: readonly {readonly sheetId: string; readonly range: Immutable<SelectionRange>; readonly columnNames: readonly string[]}[];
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
  /** Packed capture coordinates are provisional; paste composes this displacement before replay. */
  readonly deferred?: true;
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
  /** Detached copies retain caller coordinates while references follow a cell shift. */
  readonly relocate?: false;
  /** Retain the original leading name donor when an edit removes every cell
   * on its axis. References move normally; its virtual caller stays at zero. */
  readonly retainNameDonor?: true;
  /** Present for a fixed-grid cell shift; omitted for a whole-axis splice. */
  readonly lane?: {readonly start: number; readonly end: number};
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

export type RuleReferenceTransform = Extract<StructuralFormulaTransform, {kind: "convertTableToRange" | "renameName" | "renameWorkbook" | "renameSheet" | "deleteSheet" | "renameTable" | "renameTableColumns" | "invalidateTableColumns"}>;
