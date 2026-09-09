import {ownData} from "@msheet/core/owned-data";
import type {WorkbookCommandOutcome} from "@msheet/workbook-runtime";

/** Rejected transactions surface a rejecting issue; accepted transactions only
 * surface warnings. Permissive rules never create user-facing feedback. */
export function createWorkbookValidationFeedback(outcome: WorkbookCommandOutcome, id: number) {
  const kind = outcome.status === "rejected" ? "error" as const : "warning" as const;
  const issue = outcome.validation?.find(issue => issue.behavior === (kind === "error" ? "reject" : "warn"));
  return issue ? ownData({id, kind, issue}) : null;
}
export type WorkbookValidationFeedbackReadModel = NonNullable<ReturnType<typeof createWorkbookValidationFeedback>>;
