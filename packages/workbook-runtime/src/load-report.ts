/** How a load treats saved results. Both modes run the same reconstruction
 * (recalculate from authored cells, settle filters and Pivots, compare with the
 * saved results); "strict" then refuses any workbook whose report is not all
 * zero, "recompute" opens the recomputed workbook. Never persisted. */
export type WorkbookResultAgreement = "strict" | "recompute";

export const LOAD_REPORT_SAMPLE_LIMIT = 10;

export interface WorkbookLoadReportSample {
  readonly sheetId: string;
  readonly row: number;
  readonly col: number;
  readonly reason: "changed" | "resourceLimit";
}

/** What recomputation found different from the saved results. Units are kept
 * separate: cells, filtered rows, Pivots (distinct reports) and claim cells
 * (the area of dropped saved spill claims). */
export interface WorkbookLoadReport {
  /** Distinct addresses whose saved and recomputed records differ. */
  readonly changedCells: number;
  /** Distinct rows whose saved and recomputed filter visibility differ. */
  readonly changedFilterRows: number;
  /** Distinct Pivot reports whose result or source revision differs. */
  readonly changedPivots: number;
  /** Cells covered by saved spill claims that were ignored because they
   * overlapped another claim, left the worksheet or exceeded the array limit. */
  readonly droppedClaimCells: number;
  /** Formulas that exceeded a calculation limit ("recompute" shows #CALC! in each; "strict" rejects instead). */
  readonly resourceErrors: number;
  /** At most LOAD_REPORT_SAMPLE_LIMIT addresses, in sheet order then row-major. */
  readonly samples: readonly WorkbookLoadReportSample[];
  readonly semanticsChanged: boolean;
  readonly savedSemantics: number | null;
}

export function createLoadReport(counts: WorkbookLoadReport): WorkbookLoadReport {
  return Object.freeze({...counts, samples: Object.freeze(counts.samples.map(sample => Object.freeze({...sample})))});
}

/** Strict loading accepts only a report with nothing to report. */
export function describeLoadDisagreement(report: WorkbookLoadReport): string | null {
  const parts: string[] = [];
  if (report.changedCells) parts.push(`${report.changedCells} cell result(s)`);
  if (report.changedFilterRows) parts.push(`${report.changedFilterRows} filtered row(s)`);
  if (report.changedPivots) parts.push(`${report.changedPivots} PivotTable result(s)`);
  if (report.droppedClaimCells) parts.push(`${report.droppedClaimCells} saved spill claim cell(s)`);
  if (report.resourceErrors) parts.push(`${report.resourceErrors} formula(s) over a calculation limit`);
  return parts.length ? `Saved results disagree with recalculation: ${parts.join(", ")}.` : null;
}
