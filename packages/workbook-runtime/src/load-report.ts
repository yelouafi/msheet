/** How a full-document load treats saved results. Both modes run the same reconstruction
 * (recalculate from authored cells, settle filters and Pivots, compare with the
 * saved results); "strict" then refuses any workbook with changed cells, filter rows or
 * Pivots or dropped claims, "recompute" opens the recomputed workbook. Never persisted. */
export type WorkbookResultAgreement = "strict" | "recompute";

export const LOAD_REPORT_SAMPLE_LIMIT = 10;

export interface WorkbookLoadReportSample {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly reason: "changed" | "resourceLimit";
}

/** Full-document differences, or replay diagnostics when resultsCompared is false. Units are kept
 * separate: cells, filtered rows, Pivots (distinct reports) and claim cells
 * (the area of dropped saved spill claims). */
export interface WorkbookLoadReport {
  /** False for authored replay inputs: there are no saved cell/Pivot outputs to compare.
   * changedCells/changedPivots are then zero, rather than evidence of agreement. */
  readonly resultsCompared?: false;
  /** Distinct addresses whose saved and recomputed records differ. A cell whose saved result was not
   * #CALC! but recomputes to a resource error counts here and in resourceErrors. */
  readonly changedCells: number;
  /** Distinct rows whose saved and recomputed filter visibility differ. */
  readonly changedFilterRows: number;
  /** Distinct Pivot reports whose result or source revision differs. */
  readonly changedPivots: number;
  /** Cells covered by saved spill claims that were ignored because they
   * overlapped another claim, left the worksheet or exceeded the array limit. */
  readonly droppedClaimCells: number;
  /** Formulas that exceeded a calculation limit; each shows #CALC! under either agreement. Informational, not
   * a disagreement: only a changed cell (saved result differs) makes strict reject. */
  readonly resourceErrors: number;
  /** At most LOAD_REPORT_SAMPLE_LIMIT addresses, in sheet order then row-major. */
  readonly samples: readonly WorkbookLoadReportSample[];
  readonly semanticsChanged: boolean;
  readonly savedSemantics: number;
}

export function createLoadReport(counts: WorkbookLoadReport): WorkbookLoadReport {
  return Object.freeze({...counts, samples: Object.freeze(counts.samples.map(sample => Object.freeze({...sample})))});
}

/** Strict loading accepts a report with no changed cells, filter rows or Pivots and no dropped claims.
 * resourceErrors is informational: a saved #CALC! that recomputes to #CALC! agrees. */
export function describeLoadDisagreement(report: WorkbookLoadReport): string | null {
  const parts: string[] = [];
  if (report.changedCells) parts.push(`${report.changedCells} cell result(s)`);
  if (report.changedFilterRows) parts.push(`${report.changedFilterRows} filtered row(s)`);
  if (report.changedPivots) parts.push(`${report.changedPivots} PivotTable result(s)`);
  if (report.droppedClaimCells) parts.push(`${report.droppedClaimCells} saved spill claim cell(s)`);
  return parts.length ? `Saved results disagree with recalculation: ${parts.join(", ")}.` : null;
}
