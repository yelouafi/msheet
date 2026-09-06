/** Ordered committed coordinate transformations. Restoration uses exact history
 * rather than replaying inverse semantic commands. */
export interface WorkbookStructuralChange {
  readonly sheetId: string;
  readonly axis: "row" | "column";
  readonly operation: "insert" | "delete";
  readonly index: number;
  readonly count: number;
}
