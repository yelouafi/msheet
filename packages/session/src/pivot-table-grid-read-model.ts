import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
import {
  PivotSourceResolutionError,
  type PivotGeneratedCellMatch,
  type PivotTabularCellRole,
  type PivotTabularLayout,
  type PivotTabularLayoutCell,
  type SpreadsheetEngine,
} from "@msheet/workbook";
import {
  createPivotTableFilterReadModel,
  type SpreadsheetPivotTableFilterReadModel,
} from "./pivot-table-filter-read-model";

export type SpreadsheetPivotTableGridHeaderRole =
  | "rowFieldHeader"
  | "columnFieldHeader"
  | "measureHeader";

export interface SpreadsheetPivotTableGridHeaderReadModel {
  coord: CellCoord;
  fieldId?: string;
  id: string;
  label: string;
  measureId?: string;
  role: SpreadsheetPivotTableGridHeaderRole;
}

export interface SpreadsheetPivotTableGridCellReadModel {
  coord: CellCoord;
  fieldId?: string;
  id: string;
  measureId?: string;
  memberId?: string;
  role: PivotTabularCellRole;
}

export interface SpreadsheetPivotTableGridFilterReadModel {
  fieldId: string;
  filterId: string;
  isActive: boolean;
  label: string;
}

export interface SpreadsheetPivotTableGridFilterMenuTarget {
  fieldId: string;
  filterId: string;
  pivotTableId: string;
}

export interface SpreadsheetPivotTableGridFilterMenuReadModel {
  fieldLabel: string;
  filter: SpreadsheetPivotTableFilterReadModel;
  target: SpreadsheetPivotTableGridFilterMenuTarget;
}

export interface SpreadsheetPivotTableGridOverlayReadModel {
  bounds: RectBounds;
  cells: readonly SpreadsheetPivotTableGridCellReadModel[];
  filters: readonly SpreadsheetPivotTableGridFilterReadModel[];
  headers: readonly SpreadsheetPivotTableGridHeaderReadModel[];
  name: string;
  pivotTableId: string;
  sheetId: string;
}

export interface SpreadsheetPivotTableGridOverlayQuery {
  windows: readonly RectBounds[];
}

export function createPivotTableGridFilterMenuReadModel(
  engine: SpreadsheetEngine,
  match: PivotGeneratedCellMatch,
  target: SpreadsheetPivotTableGridFilterMenuTarget,
): SpreadsheetPivotTableGridFilterMenuReadModel | null {
  if (match.pivotTableId !== target.pivotTableId) return null;

  const pivotTable = engine.getPivotTable(target.pivotTableId);
  if (!pivotTable) return null;
  const filter = pivotTable.definition.filters.find(
    (candidate) => (
      candidate.id === target.filterId
      && candidate.fieldId === target.fieldId
    ),
  );
  if (!filter) return null;
  const source = engine.getPivotSource(pivotTable.sourceId);
  if (!source) return null;

  try {
    const resolved = engine.resolvePivotSource(source);
    const field = resolved.fields.find(
      (candidate) => candidate.id === target.fieldId,
    );
    if (!field) return null;
    return {
      fieldLabel: field.name,
      filter: createPivotTableFilterReadModel(
        pivotTable,
        filter,
        resolved,
        engine.getNumericBackend(),
        {
          dateOrderPreference: engine.getSettings().dateOrderPreference,
          locale: engine.getLocale(),
        },
      ),
      target: { ...target },
    };
  } catch (error) {
    if (error instanceof PivotSourceResolutionError) return null;
    throw error;
  }
}

export function createPivotTableGridOverlayReadModel(
  engine: SpreadsheetEngine,
  match: PivotGeneratedCellMatch,
  query?: SpreadsheetPivotTableGridOverlayQuery,
): SpreadsheetPivotTableGridOverlayReadModel | null {
  const pivotTable = engine.getPivotTable(match.pivotTableId);
  const resultState = engine.getPivotTableResultState(match.pivotTableId);
  if (!pivotTable || !resultState?.layout || !resultState.region) return null;
  const { layout, region } = resultState;

  const source = engine.getPivotSource(pivotTable.sourceId);
  let fieldNameById = new Map<string, string>();
  if (source) {
    try {
      fieldNameById = new Map(
        engine.resolvePivotSource(source).fields.map((field) => [
          field.id,
          field.name,
        ]),
      );
    } catch (error) {
      if (!(error instanceof PivotSourceResolutionError)) throw error;
    }
  }

  const cells: SpreadsheetPivotTableGridCellReadModel[] = [];
  const headers: SpreadsheetPivotTableGridHeaderReadModel[] = [];
  for (
    const cell of getPivotTableGridOverlayLayoutCells(
      layout,
      region.anchor,
      region.range,
      query,
    )
  ) {
    const coord = {
      row: region.anchor.row + cell.offset.row,
      col: region.anchor.col + cell.offset.col,
    };
    cells.push({
      coord,
      id: [
        match.pivotTableId,
        "cell",
        cell.offset.row,
        cell.offset.col,
      ].join(":"),
      role: cell.role,
      ...(cell.fieldId ? { fieldId: cell.fieldId } : {}),
      ...(cell.measureId ? { measureId: cell.measureId } : {}),
      ...(cell.memberId ? { memberId: cell.memberId } : {}),
    });
    if (isPivotTableGridHeaderRole(cell.role)) {
      headers.push({
        coord,
        id: [
          match.pivotTableId,
          cell.role,
          cell.offset.row,
          cell.offset.col,
        ].join(":"),
        label: typeof cell.value === "string" ? cell.value : "",
        role: cell.role,
        ...(cell.fieldId ? { fieldId: cell.fieldId } : {}),
        ...(cell.measureId ? { measureId: cell.measureId } : {}),
      });
    }
  }

  return {
    bounds: {
      topLeft: { ...region.range.start },
      bottomRight: { ...region.range.end },
    },
    cells,
    filters: pivotTable.definition.filters.map((filter) => ({
      fieldId: filter.fieldId,
      filterId: filter.id,
      isActive: filter.mode !== "exclude" || filter.items.length > 0,
      label: fieldNameById.get(filter.fieldId) ?? filter.fieldId,
    })),
    headers,
    name: pivotTable.name,
    pivotTableId: pivotTable.id,
    sheetId: pivotTable.sheetId,
  };
}

function isPivotTableGridHeaderRole(
  role: PivotGeneratedCellMatch["cell"]["role"],
): role is SpreadsheetPivotTableGridHeaderRole {
  return role === "rowFieldHeader"
    || role === "columnFieldHeader"
    || role === "measureHeader";
}

function getPivotTableGridOverlayLayoutCells(
  layout: PivotTabularLayout,
  anchor: CellCoord,
  range: { start: CellCoord; end: CellCoord },
  query: SpreadsheetPivotTableGridOverlayQuery | undefined,
): readonly PivotTabularLayoutCell[] {
  if (!query) return layout.cells;

  const indexes = new Set<number>();
  for (const window of query.windows) {
    const startRow = Math.max(range.start.row, window.topLeft.row);
    const endRow = Math.min(range.end.row, window.bottomRight.row);
    const startCol = Math.max(range.start.col, window.topLeft.col);
    const endCol = Math.min(range.end.col, window.bottomRight.col);
    if (startRow > endRow || startCol > endCol) continue;

    for (let row = startRow; row <= endRow; row += 1) {
      const rowOffset = row - anchor.row;
      for (let col = startCol; col <= endCol; col += 1) {
        indexes.add(rowOffset * layout.width + col - anchor.col);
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
