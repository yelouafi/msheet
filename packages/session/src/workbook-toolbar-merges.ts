import {toRuntimeCellRange} from "./workbook-selection-axes";
import { ownData } from "@msheet/core/owned-data";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookToolbarMergeReadModel(snapshot: WorkbookSessionSnapshot) {
  const single = snapshot.selection.ranges.length === 1, sheetId = snapshot.activeSheetId;
  const range = toRuntimeCellRange(snapshot.selection.ranges[0]);
  let inspection: ReturnType<typeof snapshot.workbook.mergeOptions> | undefined, limitReached = false;
  if (single) {
    try { inspection = snapshot.workbook.mergeOptions(sheetId, range); }
    catch (error) { if (error instanceof CalculationLimitError) limitReached = true; else throw error; }
  }
  const available = !snapshot.editing && single;
  const options = (["all", "horizontal", "vertical"] as const).map(mode => {
    const result = inspection?.modes[mode];
    if (result?.code === "calculationLimit") limitReached = true;
    return {mode, enabled: available && result?.status === "available", requiresDiscard: result?.requiresDiscard ?? false,
      command: single ? {kind: "cells.merge" as const, sheetId, range, mode, coveredContent: "reject" as const} : null,
      discardCommand: result?.requiresDiscard ? {kind: "session.confirmMerge" as const, sheetId, range, mode, expectedRevision: snapshot.workbook.revision} : null};
  });
  const hasMerge = inspection?.hasMerge ?? false;
  return ownData({hasSingleSelectionRange: single, hasMerge, limitReached, options,
    primary: {active: hasMerge, enabled: hasMerge ? available && !!inspection?.canUnmerge : options[0].enabled,
      requiresDiscard: !hasMerge && options[0].requiresDiscard,
      command: hasMerge ? {kind: "cells.unmerge" as const, sheetId, range} : options[0].command,
      discardCommand: hasMerge ? null : options[0].discardCommand},
  });
}
