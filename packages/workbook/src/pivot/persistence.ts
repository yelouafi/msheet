import {
  createPersistedPivotDefinition,
  normalizePivotDefinition,
  PIVOT_DEFINITION_SCHEMA_VERSION,
  type PersistedPivotDefinition,
} from "./definition";
import {
  cloneSpreadsheetPivotTable,
  type PivotTableId,
  type SpreadsheetPivotTable,
} from "./report";

export interface PersistedSpreadsheetPivotTableV1
  extends Omit<SpreadsheetPivotTable, "definition"> {
  definition: PersistedPivotDefinition;
}

export function createPersistedSpreadsheetPivotTable(
  pivotTable: SpreadsheetPivotTable,
): PersistedSpreadsheetPivotTableV1 {
  return {
    id: pivotTable.id,
    name: pivotTable.name,
    sourceId: pivotTable.sourceId,
    sheetId: pivotTable.sheetId,
    anchor: { ...pivotTable.anchor },
    definition: createPersistedPivotDefinition(pivotTable.definition),
    resultRevision: pivotTable.resultRevision,
  };
}

export function createPersistedSpreadsheetPivotTables(
  pivotTables: Record<PivotTableId, SpreadsheetPivotTable> | undefined,
): Record<PivotTableId, PersistedSpreadsheetPivotTableV1> {
  return Object.fromEntries(
    Object.entries(pivotTables ?? {}).map(([pivotTableId, pivotTable]) => [
      pivotTableId,
      createPersistedSpreadsheetPivotTable(pivotTable),
    ]),
  );
}

export function restorePersistedSpreadsheetPivotTable(
  pivotTable: PersistedSpreadsheetPivotTableV1,
): SpreadsheetPivotTable {
  const schemaVersion = (
    pivotTable.definition as { schemaVersion?: unknown }
  ).schemaVersion;
  if (schemaVersion !== PIVOT_DEFINITION_SCHEMA_VERSION) {
    throw new Error(
      `Unsupported persisted PivotDefinition schema version: ${String(schemaVersion)}.`,
    );
  }
  return cloneSpreadsheetPivotTable({
    ...pivotTable,
    definition: normalizePivotDefinition(pivotTable.definition),
  });
}

export function restorePersistedSpreadsheetPivotTables(
  pivotTables: Record<PivotTableId, PersistedSpreadsheetPivotTableV1> | undefined,
): Record<PivotTableId, SpreadsheetPivotTable> {
  return Object.fromEntries(
    Object.entries(pivotTables ?? {}).map(([pivotTableId, pivotTable]) => [
      pivotTableId,
      restorePersistedSpreadsheetPivotTable(pivotTable),
    ]),
  );
}
