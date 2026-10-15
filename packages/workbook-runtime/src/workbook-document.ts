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
    automaticRows?: readonly import("./row-height-resolver").WorkbookAutomaticRowHeight[];
    /** `calculationSemantics` is the engine's CALCULATION_SEMANTICS_VERSION when the file was written. */
    evaluation: Immutable<WorkbookState["evaluation"]> & {calculationSemantics: number};
    formulaEvaluations: Record<string, readonly {readonly row: number; readonly col: number; readonly data: Immutable<WorkbookState["evaluation"]>}[]>;
    cells: Record<string, readonly WorkbookDocumentResultCell[]>;
    pivots: Immutable<Record<string, CalculatedPivot>>;
    filteredRows: Immutable<Record<string, Readonly<Record<number, boolean>>>>;
  };
}

/** Adapter input for a fresh calculation. Pivot owners must have a retained capture or be explicitly
 * selected for rebuilding, and evaluation inputs must be chosen explicitly. This is
 * distinct from lossless native replay, which also supplies per-formula evaluations,
 * spill claims and the filter fixed-point seed. */
export interface WorkbookImportDocument {
  readonly authored: Omit<WorkbookDocument, "results">;
  readonly retainedPivots: WorkbookDocument["results"]["pivots"];
  /** Captured source inputs keyed by report identity. Calculate these reports
   * using their authored definitions and the imported workbook locale. */
  readonly capturedPivotSources?: Immutable<Record<string, CalculatedPivot["sourceSnapshot"]>>;
  /** Explicitly initialize these reports when the source format has no captures. */
  readonly rebuildPivots?: readonly string[];
  readonly evaluation: Immutable<WorkbookState["evaluation"]> & {calculationSemantics?: number};
}

/** Lossless authored inputs and the minimal state needed to replay calculation.
 * No calculated cell values or derived Pivot reports are accepted here. This
 * contract uses the same private preparation and one-shot adoption as documents. */
export interface WorkbookRecalculationInput {
  readonly kind: "authored-recalculation";
  readonly authored: Omit<WorkbookDocument, "results" | "sheets"> & {readonly sheets: Record<string,
    Omit<WorkbookDocumentSheet, "cells"> & {readonly cells: WorkbookDocumentSheet["cells"] | import("./authored-cell-pages").AuthoredCellPages}>};
  readonly replay: Omit<WorkbookDocument["results"], "cells" | "pivots"> & {
    readonly spillClaims: Record<string, readonly {readonly row: number; readonly col: number;
      readonly data: {readonly height: number; readonly width: number}}[]>;
    readonly pivots: Immutable<Record<string, Pick<CalculatedPivot,
      "sourceSnapshot" | "definitionSnapshot" | "locale" | "sourceRevision" | "resultRevision">>>;
  };
}
