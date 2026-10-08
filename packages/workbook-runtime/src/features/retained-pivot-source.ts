import type {AuthoredPivot, CalculatedPivot} from "../model/workbook";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";

/** A manual source shares its latest published capture with newly created reports.
 * Explicit report-only refreshes can leave siblings at older source revisions. */
export function latestRetainedPivotSource(sourceId: string,
  reports: Readonly<Record<string, Immutable<Pick<AuthoredPivot, "sourceId">>>>,
  results: Readonly<Record<string, Immutable<Pick<CalculatedPivot, "sourceRevision" | "sourceSnapshot">>>>,
  budget: CalculationBudget) {
  let retained: Immutable<CalculatedPivot>["sourceSnapshot"] | undefined;
  for (const id in reports) {
    if (!Object.hasOwn(reports, id)) continue;
    budget.charge("maxCellReads", 1);
    if (reports[id].sourceId !== sourceId) continue;
    const result = results[id];
    if (result && (!retained || result.sourceRevision > retained.source.revision)) retained = result.sourceSnapshot;
  }
  return retained;
}
