import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { isNumericValue } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type {
  PivotComputationErrorCode,
  PivotDefinition,
  PivotMemberNode,
  PivotMemberReference,
  PivotResult,
  PivotResultCell,
} from "./types";
import type {
  PivotSource,
  PivotSourceId,
  PivotSourceResolutionErrorCode,
} from "./source";

export type PivotTableId = string;

export interface SpreadsheetPivotTable {
  id: PivotTableId;
  name: string;
  sourceId: PivotSourceId;
  definition: PivotDefinition;
  sourceRevision: number;
  resultRevision: number;
}

export interface CreatePivotTableInput {
  name?: string;
  sourceId: PivotSourceId;
  definition: PivotDefinition;
}

export type PivotRefreshErrorCode =
  | "missingPivotTable"
  | "missingSource"
  | "invalidName"
  | "nameConflict"
  | "sourceResolution"
  | "computation";

export interface PivotRefreshError {
  code: PivotRefreshErrorCode;
  message: string;
  pivotTableId?: PivotTableId;
  sourceId?: PivotSourceId;
  detailCode?: PivotSourceResolutionErrorCode | PivotComputationErrorCode;
}

export interface PivotTableResultState {
  pivotTableId: PivotTableId;
  sourceRevision: number;
  resultRevision: number;
  result: PivotResult | null;
  lastRefreshError?: PivotRefreshError;
}

export type PivotTableRefreshResult =
  | {
      ok: true;
      pivotTable: SpreadsheetPivotTable;
      resultState: PivotTableResultState;
    }
  | {
      ok: false;
      error: PivotRefreshError;
      pivotTable?: SpreadsheetPivotTable;
      previousResultState?: PivotTableResultState;
    };

export type PivotSourceUpdateResult =
  | {
      ok: true;
      source: PivotSource;
      pivotTables: readonly SpreadsheetPivotTable[];
    }
  | {
      ok: false;
      error: PivotRefreshError;
    };

export function clonePivotSource(source: PivotSource): PivotSource {
  return source.kind === "range"
    ? {
        ...source,
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
        },
        fieldIds: [...source.fieldIds],
      }
    : { ...source };
}

export function clonePivotSources(
  sources: Record<PivotSourceId, PivotSource> | undefined,
): Record<PivotSourceId, PivotSource> {
  return Object.fromEntries(
    Object.entries(sources ?? {}).map(([sourceId, source]) => [
      sourceId,
      clonePivotSource(source),
    ]),
  );
}

export function clonePivotDefinition(
  definition: PivotDefinition,
): PivotDefinition {
  return {
    rowFieldIds: [...definition.rowFieldIds],
    columnFieldIds: [...definition.columnFieldIds],
    filters: definition.filters.map((filter) => ({
      ...filter,
      items: filter.items.map(clonePivotCellValue),
    })),
    measures: definition.measures.map((measure) => ({ ...measure })),
  };
}

export function cloneSpreadsheetPivotTable(
  pivotTable: SpreadsheetPivotTable,
): SpreadsheetPivotTable {
  return {
    ...pivotTable,
    definition: clonePivotDefinition(pivotTable.definition),
  };
}

export function cloneSpreadsheetPivotTables(
  pivotTables: Record<PivotTableId, SpreadsheetPivotTable> | undefined,
): Record<PivotTableId, SpreadsheetPivotTable> {
  return Object.fromEntries(
    Object.entries(pivotTables ?? {}).map(([pivotTableId, pivotTable]) => [
      pivotTableId,
      cloneSpreadsheetPivotTable(pivotTable),
    ]),
  );
}

export function clonePivotTableResultState(
  state: PivotTableResultState,
): PivotTableResultState {
  return {
    ...state,
    result: state.result ? clonePivotResult(state.result) : null,
    ...(state.lastRefreshError
      ? { lastRefreshError: { ...state.lastRefreshError } }
      : {}),
  };
}

function clonePivotResult(result: PivotResult): PivotResult {
  return {
    rowTree: result.rowTree.map(clonePivotMemberNode),
    columnTree: result.columnTree.map(clonePivotMemberNode),
    measures: result.measures.map((measure) => ({ ...measure })),
    cells: result.cells.map(clonePivotResultCell),
    sourceRecordCount: result.sourceRecordCount,
    includedRecordCount: result.includedRecordCount,
  };
}

function clonePivotMemberNode(node: PivotMemberNode): PivotMemberNode {
  return {
    ...node,
    value: clonePivotCellValue(node.value),
    children: node.children.map(clonePivotMemberNode),
  };
}

function clonePivotResultCell(cell: PivotResultCell): PivotResultCell {
  return {
    ...cell,
    value: clonePivotCellValue(cell.value),
    coordinates: {
      row: cell.coordinates.row.map(clonePivotMemberReference),
      column: cell.coordinates.column.map(clonePivotMemberReference),
      measureId: cell.coordinates.measureId,
    },
  };
}

function clonePivotMemberReference(
  reference: PivotMemberReference,
): PivotMemberReference {
  return {
    ...reference,
    value: clonePivotCellValue(reference.value),
  };
}

function clonePivotCellValue(value: CellValue): CellValue {
  if (isSpreadsheetErrorLike(value)) {
    return new SpreadsheetError(value.type, value.message);
  }
  if (isNumericValue(value)) {
    return { ...value };
  }
  return value;
}

function isSpreadsheetErrorLike(
  value: CellValue,
): value is SpreadsheetError {
  if (value instanceof SpreadsheetError) return true;
  if (typeof value !== "object" || value === null || !("type" in value)) {
    return false;
  }
  return Object.values(ErrorType).includes(
    (value as { type: ErrorType }).type,
  );
}
