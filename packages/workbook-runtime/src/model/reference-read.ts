import type { CellRange } from "@msheet/core/types";
import type { Immutable } from "../internal/owned-data";
import type { CellData } from "./cell";
import type { StoredDomain } from "./value";

export type WorkbookCellSnapshot = Immutable<StoredDomain<CellData>>;

export interface WorkbookReferenceArea {
  readonly sheetId: string;
  readonly range: Immutable<CellRange>;
}
export interface WorkbookReferenceCells extends WorkbookReferenceArea {
  /** Dense row-major entries. Null means no cell, preserving positional blanks. */
  readonly cells: readonly {readonly row: number; readonly col: number; readonly cell: WorkbookCellSnapshot | null}[];
}
