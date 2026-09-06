import type {
  CellCoord,
  CellRange,
} from "@msheet/core/types";
import {
  clonePivotGeneratedRegion,
  clonePivotTabularLayout,
  clonePivotTabularLayoutCell,
  type PivotGeneratedRegion,
  type PivotTabularLayout,
  type PivotTabularLayoutCell,
} from "./layout";
import type {
  PivotComputationErrorCode,
  PivotDefinition,
  PivotMemberNode,
  PivotMemberReference,
  NormalizedPivotDefinition,
  PivotResult,
  PivotResultCell,
} from "./types";
import {
  normalizePivotRefreshPolicy,
  normalizePivotSourceRevision,
  type PivotSource,
  type PivotSourceId,
  type PivotSourceResolutionErrorCode,
  type ResolvedPivotSourceField,
} from "./source";
import { clonePivotCellValue } from "./value";
import {
  clonePivotMeasure,
  normalizePivotDefinition,
} from "./definition";
import type { PivotSemanticLookupIndex } from "./semantic-index";

export type PivotTableId = string;

export interface SpreadsheetPivotTable {
  id: PivotTableId;
  name: string;
  sourceId: PivotSourceId;
  sheetId: string;
  anchor: CellCoord;
  definition: NormalizedPivotDefinition;
  resultRevision: number;
}

export interface CreatePivotTableInput {
  name?: string;
  sourceId: PivotSourceId;
  sheetId: string;
  anchor: CellCoord;
  definition: PivotDefinition;
}

export type PivotRefreshErrorCode =
  | "missingPivotTable"
  | "missingSource"
  | "missingDestinationSheet"
  | "invalidDestination"
  | "destinationOutOfBounds"
  | "collision"
  | "invalidName"
  | "nameConflict"
  | "dependencyCycle"
  | "sourceResolution"
  | "computation"
  | "computationCanceled"
  | "staleComputation";

export type PivotCollisionKind =
  | "source"
  | "cell"
  | "merge"
  | "spill"
  | "table"
  | "pivotTable";

export interface PivotBlockingRegion {
  kind: PivotCollisionKind;
  sheetId: string;
  range: CellRange;
  objectId?: string;
}

export interface PivotRefreshError {
  code: PivotRefreshErrorCode;
  message: string;
  pivotTableId?: PivotTableId;
  sourceId?: PivotSourceId;
  detailCode?: PivotSourceResolutionErrorCode | PivotComputationErrorCode;
  blockingRegion?: PivotBlockingRegion;
}

export type { PivotSourceMember } from "@msheet/pivot";
import type { PivotSourceMember } from "@msheet/pivot";

export interface PivotTableResultState {
  pivotTableId: PivotTableId;
  sourceRevision: number;
  resultRevision: number;
  sourceFields: readonly ResolvedPivotSourceField[] | null;
  sourceMembers?: readonly PivotSourceMember[] | null;
  result: PivotResult | null;
  /** Immutable semantic lookups built once for this published result revision. */
  semanticIndex: PivotSemanticLookupIndex | null;
  layout: PivotTabularLayout | null;
  region: PivotGeneratedRegion | null;
  lastRefreshError?: PivotRefreshError;
}

export interface PivotTableRefreshTask {
  cancel(): void;
  result: Promise<PivotTableRefreshResult>;
}

export interface PivotTableRefreshAllTask {
  cancel(): void;
  result: Promise<PivotTableRefreshAllResult>;
}

export interface PivotTableResultWindowQuery {
  ranges?: readonly CellRange[];
}

export interface PivotTableResultWindowLayout {
  width: number;
  height: number;
  headerRowCount: number;
  rowHeaderColumnCount: number;
  cells: readonly PivotTabularLayoutCell[];
}

export interface PivotTableResultWindow {
  pivotTableId: PivotTableId;
  sourceRevision: number;
  resultRevision: number;
  sourceFields: readonly ResolvedPivotSourceField[] | null;
  sourceMembers: readonly PivotSourceMember[] | null;
  layoutWindow: PivotTableResultWindowLayout | null;
  region: PivotGeneratedRegion | null;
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

export type PivotTableRefreshAllResult =
  | {
      ok: true;
      sources: readonly PivotSource[];
      pivotTables: readonly SpreadsheetPivotTable[];
    }
  | {
      ok: false;
      error: PivotRefreshError;
    };

export interface PivotTableDestination {
  sheetId: string;
  anchor: CellCoord;
}

export function clonePivotSource(source: PivotSource): PivotSource {
  return source.kind === "range"
    ? {
        ...source,
        revision: normalizePivotSourceRevision(source.revision),
        refreshPolicy: normalizePivotRefreshPolicy(source.refreshPolicy),
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
        },
        fieldIds: [...source.fieldIds],
      }
    : {
        ...source,
        revision: normalizePivotSourceRevision(source.revision),
        refreshPolicy: normalizePivotRefreshPolicy(source.refreshPolicy),
      };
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
): NormalizedPivotDefinition {
  return normalizePivotDefinition(definition);
}

export function cloneSpreadsheetPivotTable(
  pivotTable: SpreadsheetPivotTable,
): SpreadsheetPivotTable {
  return {
    id: pivotTable.id,
    name: pivotTable.name,
    sourceId: pivotTable.sourceId,
    sheetId: pivotTable.sheetId,
    anchor: { ...pivotTable.anchor },
    definition: clonePivotDefinition(pivotTable.definition),
    resultRevision: pivotTable.resultRevision,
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
    sourceFields: state.sourceFields?.map((field) => ({
      ...field,
      ...(field.dateGrouping
        ? {
            dateGrouping: {
              ...field.dateGrouping,
              ...(field.dateGrouping.memberLabels
                ? { memberLabels: [...field.dateGrouping.memberLabels] }
                : {}),
            },
          }
        : {}),
      ...(field.numericGrouping
        ? {
            numericGrouping: {
              sourceFieldId: field.numericGrouping.sourceFieldId,
              start: { ...field.numericGrouping.start },
              end: { ...field.numericGrouping.end },
              step: { ...field.numericGrouping.step },
            },
          }
        : {}),
      ...(field.manualGrouping
        ? {
            manualGrouping: {
              sourceFieldId: field.manualGrouping.sourceFieldId,
              groups: field.manualGrouping.groups.map((group) => ({ ...group })),
            },
          }
        : {}),
    })) ?? null,
    sourceMembers: state.sourceMembers?.map((member) => ({
      ...member,
      value: clonePivotCellValue(member.value),
    })) ?? null,
    result: state.result ? clonePivotResult(state.result) : null,
    semanticIndex: state.semanticIndex,
    layout: state.layout ? clonePivotTabularLayout(state.layout) : null,
    region: state.region ? clonePivotGeneratedRegion(state.region) : null,
    ...(state.lastRefreshError
      ? {
          lastRefreshError: {
            ...state.lastRefreshError,
            ...(state.lastRefreshError.blockingRegion
              ? {
                  blockingRegion: clonePivotBlockingRegion(
                    state.lastRefreshError.blockingRegion,
                  ),
                }
              : {}),
          },
        }
      : {}),
  };
}

export function createPivotTableResultWindow(
  state: PivotTableResultState,
  query?: PivotTableResultWindowQuery,
): PivotTableResultWindow {
  return {
    pivotTableId: state.pivotTableId,
    sourceRevision: state.sourceRevision,
    resultRevision: state.resultRevision,
    sourceFields: state.sourceFields?.map((field) => ({
      ...field,
      ...(field.dateGrouping
        ? {
            dateGrouping: {
              ...field.dateGrouping,
              ...(field.dateGrouping.memberLabels
                ? { memberLabels: [...field.dateGrouping.memberLabels] }
                : {}),
            },
          }
        : {}),
      ...(field.numericGrouping
        ? {
            numericGrouping: {
              sourceFieldId: field.numericGrouping.sourceFieldId,
              start: { ...field.numericGrouping.start },
              end: { ...field.numericGrouping.end },
              step: { ...field.numericGrouping.step },
            },
          }
        : {}),
      ...(field.manualGrouping
        ? {
            manualGrouping: {
              sourceFieldId: field.manualGrouping.sourceFieldId,
              groups: field.manualGrouping.groups.map((group) => ({ ...group })),
            },
          }
        : {}),
    })) ?? null,
    sourceMembers: state.sourceMembers?.map((member) => ({
      ...member,
      value: clonePivotCellValue(member.value),
    })) ?? null,
    layoutWindow: state.layout
      ? {
          width: state.layout.width,
          height: state.layout.height,
          headerRowCount: state.layout.headerRowCount,
          rowHeaderColumnCount: state.layout.rowHeaderColumnCount,
          cells: getPivotTableResultWindowCells(
            state.layout,
            state.region,
            query,
          ).map(clonePivotTabularLayoutCell),
        }
      : null,
    region: state.region ? clonePivotGeneratedRegion(state.region) : null,
  };
}

function getPivotTableResultWindowCells(
  layout: PivotTabularLayout,
  region: PivotGeneratedRegion | null,
  query: PivotTableResultWindowQuery | undefined,
): readonly PivotTabularLayoutCell[] {
  if (!query?.ranges) return layout.cells;
  if (!region || query.ranges.length === 0) return [];

  const indexes = new Set<number>();
  for (const range of query.ranges) {
    const rangeStartRow = Math.min(range.start.row, range.end.row);
    const rangeEndRow = Math.max(range.start.row, range.end.row);
    const rangeStartCol = Math.min(range.start.col, range.end.col);
    const rangeEndCol = Math.max(range.start.col, range.end.col);
    const startRow = Math.max(region.range.start.row, rangeStartRow);
    const endRow = Math.min(region.range.end.row, rangeEndRow);
    const startCol = Math.max(region.range.start.col, rangeStartCol);
    const endCol = Math.min(region.range.end.col, rangeEndCol);
    if (startRow > endRow || startCol > endCol) continue;

    for (let row = startRow; row <= endRow; row += 1) {
      const rowOffset = row - region.anchor.row;
      for (let col = startCol; col <= endCol; col += 1) {
        indexes.add(
          rowOffset * layout.width + col - region.anchor.col,
        );
      }
    }
  }

  return [...indexes]
    .sort((left, right) => left - right)
    .flatMap((index) => {
      const cell = layout.cells[index];
      return cell ? [cell] : [];
    });
}

export function clonePivotBlockingRegion(
  region: PivotBlockingRegion,
): PivotBlockingRegion {
  return {
    ...region,
    range: {
      start: { ...region.range.start },
      end: { ...region.range.end },
    },
  };
}

function clonePivotResult(result: PivotResult): PivotResult {
  return {
    rowTree: result.rowTree.map(clonePivotMemberNode),
    columnTree: result.columnTree.map(clonePivotMemberNode),
    measures: result.measures.map(clonePivotMeasure),
    cells: result.cells.map(clonePivotResultCell),
    groupCells: result.groupCells.map(clonePivotResultCell),
    sourceRecordCount: result.sourceRecordCount,
    includedRecordCount: result.includedRecordCount,
  };
}

function clonePivotMemberNode(node: PivotMemberNode): PivotMemberNode {
  return {
    ...node,
    value: clonePivotCellValue(node.value),
    displayValue: clonePivotCellValue(node.displayValue),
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
    displayValue: clonePivotCellValue(reference.displayValue),
  };
}
