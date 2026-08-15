import { clonePivotDefinition, clonePivotTableResultState } from "./report";
import { createPivotGeneratedRegion } from "./layout";
import type {
  PivotTableDestination,
  PivotTableId,
  PivotTableResultState,
  SpreadsheetPivotTable,
} from "./report";
import { isPivotPlacementError } from "./placement";
import type { PivotDefinition } from "./types";

export interface PreparedPivotTableDuplicate {
  pivotTable: SpreadsheetPivotTable;
  resultState: PivotTableResultState;
}

export function preparePivotTableDuplicate(
  sourcePivotTable: SpreadsheetPivotTable,
  sourceResultState: PivotTableResultState,
  destination: PivotTableDestination,
  pivotTableId: PivotTableId,
  name: string,
): PreparedPivotTableDuplicate {
  if (!sourceResultState.layout) {
    throw new Error("A PivotTable duplicate requires a published layout.");
  }
  const pivotTable: SpreadsheetPivotTable = {
    id: pivotTableId,
    name,
    sourceId: sourcePivotTable.sourceId,
    sheetId: destination.sheetId,
    anchor: { ...destination.anchor },
    definition: clonePivotDefinitionForDuplicate(
      sourcePivotTable.definition,
      pivotTableId,
    ),
    resultRevision: 1,
  };
  const retainedError = sourceResultState.lastRefreshError
    && !isPivotPlacementError(sourceResultState.lastRefreshError)
    && sourceResultState.lastRefreshError.code !== "dependencyCycle"
    ? {
        ...sourceResultState.lastRefreshError,
        pivotTableId,
      }
    : undefined;
  const resultState = clonePivotTableResultState({
    ...sourceResultState,
    pivotTableId,
    resultRevision: pivotTable.resultRevision,
    region: createPivotGeneratedRegion(
      destination.sheetId,
      destination.anchor,
      sourceResultState.layout,
    ),
    ...(retainedError ? { lastRefreshError: retainedError } : {}),
  });
  if (!retainedError) delete resultState.lastRefreshError;
  return { pivotTable, resultState };
}

function clonePivotDefinitionForDuplicate(
  definition: PivotDefinition,
  pivotTableId: PivotTableId,
): ReturnType<typeof clonePivotDefinition> {
  const clone = clonePivotDefinition(definition);
  return clonePivotDefinition({
    ...clone,
    filters: clone.filters.map((filter, index) => ({
      ...filter,
      id: `${pivotTableId}:filter:${index + 1}`,
    })),
  });
}
