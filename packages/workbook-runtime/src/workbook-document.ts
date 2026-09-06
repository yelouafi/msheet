import type { Immutable } from "./internal/owned-data";
import type { AuthoredCell, AuthoredSheet, AuthoredWorkbook, CalculatedCell, CalculatedPivot, WorkbookState } from "./model/workbook";

/** Logical coordinates and authored data, independent of the runtime's sparse
 * tree topology. Formula text and literal inputs remain distinct from results. */
export interface WorkbookDocumentCell {
  readonly row: number;
  readonly col: number;
  readonly data: Immutable<AuthoredCell>;
}
export interface WorkbookDocumentResultCell {
  readonly row: number;
  readonly col: number;
  readonly data: Immutable<CalculatedCell>;
}
export interface WorkbookDocumentSheet extends Omit<AuthoredSheet, "cells"> {
  cells: readonly WorkbookDocumentCell[];
}

/** Format-neutral durable document. Native and external format adapters own
 * envelopes, versioning and compatibility policy. Derived indexes, publication
 * revisions, history handles and identity allocator implementation are excluded.
 * Retained semantic results are separate: manually refreshed Pivot sources must
 * not be silently recaptured from newer authored cells during persistence. */
export interface WorkbookDocument extends Omit<AuthoredWorkbook, "sheets"> {
  sheets: Record<string, WorkbookDocumentSheet>;
  results: {
    evaluation: Immutable<WorkbookState["evaluation"]>;
    formulaEvaluations: Record<string, readonly {readonly row: number; readonly col: number; readonly data: Immutable<WorkbookState["evaluation"]>}[]>;
    cells: Record<string, readonly WorkbookDocumentResultCell[]>;
    pivots: Immutable<Record<string, CalculatedPivot>>;
    filteredRows: Immutable<Record<string, Readonly<Record<number, boolean>>>>;
  };
}
