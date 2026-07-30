import type {
  CellCoord,
  CellRange,
  CellValue,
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
  PivotResult,
  PivotResultCell,
} from "./types";
import {
  normalizePivotSourceRevision,
  type PivotSource,
  type PivotSourceId,
  type PivotSourceResolutionErrorCode,
  type ResolvedPivotSourceField,
} from "./source";
import { clonePivotCellValue } from "./value";

export type PivotTableId = string;

export interface SpreadsheetPivotTable {
  id: PivotTableId;
  name: string;
  sourceId: PivotSourceId;
  sheetId: string;
  anchor: CellCoord;
  definition: PivotDefinition;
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
  | "computation";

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

export interface PivotSourceMember {
  fieldId: string;
  value: CellValue;
  count: number;
}

export interface PivotTableResultState {
  pivotTableId: PivotTableId;
  sourceRevision: number;
  resultRevision: number;
  sourceFields: readonly ResolvedPivotSourceField[] | null;
  sourceMembers?: readonly PivotSourceMember[] | null;
  result: PivotResult | null;
  layout: PivotTabularLayout | null;
  region: PivotGeneratedRegion | null;
  lastRefreshError?: PivotRefreshError;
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

export interface PivotTableDestination {
  sheetId: string;
  anchor: CellCoord;
}

export function clonePivotSource(source: PivotSource): PivotSource {
  return source.kind === "range"
    ? {
        ...source,
        revision: normalizePivotSourceRevision(source.revision),
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
        },
        fieldIds: [...source.fieldIds],
      }
    : {
        ...source,
        revision: normalizePivotSourceRevision(source.revision),
      };
}

export function clonePivotSources(
  sources: Record<PivotSourceId, PivotSource> | undefined,
  pivotTables?: Record<PivotTableId, SpreadsheetPivotTable> | undefined,
): Record<PivotSourceId, PivotSource> {
  const cloned = Object.fromEntries(
    Object.entries(sources ?? {}).map(([sourceId, source]) => [
      sourceId,
      clonePivotSource(source),
    ]),
  );
  for (const pivotTable of Object.values(pivotTables ?? {})) {
    const legacyRevision = (pivotTable as SpreadsheetPivotTable & {
      sourceRevision?: number;
    }).sourceRevision;
    const source = cloned[pivotTable.sourceId];
    if (!source || !legacyRevision) continue;
    source.revision = Math.max(
      source.revision,
      normalizePivotSourceRevision(legacyRevision),
    );
  }
  return cloned;
}

export function clonePivotDefinition(
  definition: PivotDefinition,
): PivotDefinition {
  return {
    rowFieldIds: [...definition.rowFieldIds],
    columnFieldIds: [...definition.columnFieldIds],
    ...(definition.collapsedRowMemberIds
      ? { collapsedRowMemberIds: [...definition.collapsedRowMemberIds] }
      : {}),
    ...(definition.collapsedColumnMemberIds
      ? { collapsedColumnMemberIds: [...definition.collapsedColumnMemberIds] }
      : {}),
    filters: definition.filters.map((filter) => (
      filter.kind === "items" || filter.kind === "axisItems"
        ? {
            ...filter,
            items: filter.items.map(clonePivotCellValue),
          }
        : filter.kind === "value"
          ? {
              ...filter,
              value: { ...filter.value },
              ...(filter.secondValue
                ? { secondValue: { ...filter.secondValue } }
                : {}),
            }
          : { ...filter }
    )),
    measures: definition.measures.map((measure) => ({ ...measure })),
    ...(definition.grandTotalMode
      ? { grandTotalMode: definition.grandTotalMode }
      : {}),
    ...(definition.subtotals
      ? { subtotals: definition.subtotals.map((rule) => ({ ...rule })) }
      : {}),
    ...(definition.reportLayout
      ? { reportLayout: definition.reportLayout }
      : {}),
    ...(definition.repeatItemLabels !== undefined
      ? { repeatItemLabels: definition.repeatItemLabels }
      : {}),
    ...(definition.showItemsWithNoDataFieldIds
      ? {
          showItemsWithNoDataFieldIds: [
            ...definition.showItemsWithNoDataFieldIds,
          ],
        }
      : {}),
    ...(definition.style
      ? { style: { ...definition.style } }
      : {}),
    sort: (definition.sort ?? []).map((rule) => ({
      ...rule,
      by: { ...rule.by },
    })),
  };
}

export function cloneSpreadsheetPivotTable(
  pivotTable: SpreadsheetPivotTable,
): SpreadsheetPivotTable {
  return {
    id: pivotTable.id,
    name: pivotTable.name,
    sourceId: pivotTable.sourceId,
    sheetId: pivotTable.sheetId ?? "",
    anchor: pivotTable.anchor ? { ...pivotTable.anchor } : { row: 0, col: 0 },
    definition: clonePivotDefinition(pivotTable.definition),
    resultRevision: Number.isInteger(pivotTable.resultRevision)
      && pivotTable.resultRevision > 0
      ? pivotTable.resultRevision
      : 1,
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
    sourceFields: state.sourceFields?.map((field) => ({ ...field })) ?? null,
    sourceMembers: state.sourceMembers?.map((member) => ({
      ...member,
      value: clonePivotCellValue(member.value),
    })) ?? null,
    result: state.result ? clonePivotResult(state.result) : null,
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
    sourceFields: state.sourceFields?.map((field) => ({ ...field })) ?? null,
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
    measures: result.measures.map((measure) => ({ ...measure })),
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
