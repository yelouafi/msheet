import type { SpreadsheetDocumentState } from "../document-state";
import { PivotComputationError } from "./types";
import { PivotSourceResolutionError, type PivotSourceId } from "./source";
import {
  clonePivotBlockingRegion,
  type PivotRefreshError,
  type PivotTableId,
  type PivotTableResultState,
} from "./report";

export interface PivotRefreshErrorContext {
  pivotTableId?: PivotTableId;
  sourceId?: PivotSourceId;
}

export function recordPivotRefreshErrors(
  document: SpreadsheetDocumentState,
  resultStates: Map<PivotTableId, PivotTableResultState>,
  pivotTableIds: readonly PivotTableId[],
  error: PivotRefreshError,
): boolean {
  let changed = false;
  for (const pivotTableId of pivotTableIds) {
    const pivotTable = document.pivotTables[pivotTableId];
    if (!pivotTable) continue;
    const previous = resultStates.get(pivotTableId);
    resultStates.set(pivotTableId, {
      pivotTableId,
      sourceRevision: previous?.sourceRevision
        ?? document.pivotSources[pivotTable.sourceId]?.revision
        ?? 1,
      resultRevision: previous?.resultRevision ?? pivotTable.resultRevision,
      sourceFields: previous?.sourceFields ?? null,
      sourceMembers: previous?.sourceMembers ?? null,
      result: previous?.result ?? null,
      semanticIndex: previous?.semanticIndex ?? null,
      layout: previous?.layout ?? null,
      region: previous?.region ?? null,
      lastRefreshError: {
        ...error,
        ...(error.blockingRegion
          ? { blockingRegion: clonePivotBlockingRegion(error.blockingRegion) }
          : {}),
        pivotTableId,
        sourceId: error.sourceId ?? pivotTable.sourceId,
      },
    });
    changed = true;
  }
  return changed;
}

export function createPivotRefreshError(
  error: unknown,
  context: PivotRefreshErrorContext,
): PivotRefreshError {
  if (error instanceof PivotSourceResolutionError) {
    return {
      code: "sourceResolution",
      message: error.message,
      ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
      ...(context.sourceId || error.sourceId
        ? { sourceId: context.sourceId ?? error.sourceId }
        : {}),
      detailCode: error.code,
    };
  }
  if (error instanceof PivotComputationError) {
    return {
      code: "computation",
      message: error.message,
      ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
      ...(context.sourceId ? { sourceId: context.sourceId } : {}),
      detailCode: error.code,
    };
  }
  throw error;
}

export function createPivotExecutionRefreshError(
  error: unknown,
  context: PivotRefreshErrorContext,
): PivotRefreshError {
  if (error instanceof PivotComputationError) {
    return createPivotRefreshError(error, context);
  }
  return {
    code: "computation",
    message: error instanceof Error
      ? error.message
      : "PivotTable host computation failed.",
    ...(context.pivotTableId ? { pivotTableId: context.pivotTableId } : {}),
    ...(context.sourceId ? { sourceId: context.sourceId } : {}),
  };
}
