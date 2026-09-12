import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord } from "@msheet/core/types";
import {PivotSourceResolutionError} from "@msheet/pivot";
import type {
  PivotAxisItemFilter,
  PivotItemFilter,
  PivotStyleId,
} from "@msheet/core/pivot-definition";
import type {
  PivotGeneratedCellMatch,
  SpreadsheetEngine,
} from "@msheet/workbook";
import type {
  PivotTabularCellRole,
} from "@msheet/pivot";
import {
  createPivotTableAxisFieldReadModel,
  type SpreadsheetPivotTableAxisFieldReadModel,
} from "./pivot-table-axis-field-read-model";
import {
  createPivotTableAxisItemFilterReadModelFromMembers,
  createPivotTableFilterReadModel,
  type SpreadsheetPivotTableFilterReadModel,
} from "./pivot-table-filter-read-model";

export type SpreadsheetPivotTableGridHeaderRole =
  | "rowFieldHeader"
  | "columnFieldHeader"
  | "measureHeader";

export interface SpreadsheetPivotTableGridHeaderReadModel {
  axisField?: SpreadsheetPivotTableAxisFieldReadModel;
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
  memberExpansion?: SpreadsheetPivotTableGridMemberExpansionReadModel;
  memberId?: string;
  role: PivotTabularCellRole;
}

export interface SpreadsheetPivotTableCellStyleReadModel {
  bandedColumns: boolean;
  bandedRows: boolean;
  bodyRowIndex: number;
  dataColumnIndex: number;
  role: PivotTabularCellRole;
  showColumnHeaders: boolean;
  showRowHeaders: boolean;
  styleId: PivotStyleId;
}

export interface SpreadsheetPivotTableGridMemberExpansionReadModel {
  axis: "row" | "column";
  command:
    | {
        kind: "setPivotTableRowMemberExpanded";
        pivotTableId: string;
        memberId: string;
        expanded: boolean;
      }
    | {
        kind: "setPivotTableColumnMemberExpanded";
        pivotTableId: string;
        memberId: string;
        expanded: boolean;
      };
  isExpanded: boolean;
  label: string;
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

export function createPivotTableCellStyleReadModel(
  engine: SpreadsheetEngine,
  sheetId: string,
  row: number,
  col: number,
): SpreadsheetPivotTableCellStyleReadModel | undefined {
  const match = engine.getPivotGeneratedCell(sheetId, row, col);
  if (!match) return undefined;

  return {
    ...match.style,
    bodyRowIndex: match.cell.offset.row - match.headerRowCount,
    dataColumnIndex: match.cell.offset.col - match.rowHeaderColumnCount,
    role: match.cell.role,
  };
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
    (candidate): candidate is PivotItemFilter => (
      candidate.kind === "items"
      &&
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
    const settings = engine.getSettings();
    return {
      fieldLabel: field.name,
      filter: createPivotTableFilterReadModel(
        pivotTable,
        filter,
        resolved,
        engine.getNumericBackend(),
        {
          dateOrderPreference: settings.dateOrderPreference,
          decimalSeparator: settings.decimalSeparator,
          locale: engine.getLocale(),
          thousandsSeparator: settings.thousandsSeparator,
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
  const resultWindow = engine.getPivotTableResultWindow(
    match.pivotTableId,
    query
      ? {
          ranges: query.windows.map((window) => ({
            start: { ...window.topLeft },
            end: { ...window.bottomRight },
          })),
        }
      : undefined,
  );
  if (!pivotTable || !resultWindow?.layoutWindow || !resultWindow.region) {
    return null;
  }
  const { layoutWindow, region } = resultWindow;

  const fieldNameById = new Map(
    (resultWindow.sourceFields ?? []).map((field) => [
      field.id,
      field.name,
    ]),
  );
  const authoredAxisFieldIds = new Set([
    ...pivotTable.definition.rowFieldIds,
    ...pivotTable.definition.columnFieldIds,
  ]);
  const effectiveAxisFieldIds = new Set(
    (resultWindow.sourceFields ?? []).flatMap((field) => {
      const sourceFieldId = field.dateGrouping?.sourceFieldId
        ?? field.numericGrouping?.sourceFieldId
        ?? field.manualGrouping?.sourceFieldId;
      return authoredAxisFieldIds.has(field.id)
        || (sourceFieldId !== undefined && authoredAxisFieldIds.has(sourceFieldId))
        ? [field.id]
        : [];
    }),
  );

  const cells: SpreadsheetPivotTableGridCellReadModel[] = [];
  const headers: SpreadsheetPivotTableGridHeaderReadModel[] = [];
  for (const cell of layoutWindow.cells) {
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
      ...(cell.hasChildren && cell.memberId && cell.memberExpansionAxis
        ? {
            memberExpansion: {
              axis: cell.memberExpansionAxis,
              command: {
                kind: cell.memberExpansionAxis === "row"
                  ? "setPivotTableRowMemberExpanded" as const
                  : "setPivotTableColumnMemberExpanded" as const,
                pivotTableId: pivotTable.id,
                memberId: cell.memberId,
                expanded: cell.isCollapsed === true,
              },
              isExpanded: cell.isCollapsed !== true,
              label: typeof cell.value === "string" ? cell.value : "",
            },
          }
        : {}),
      ...(cell.memberId ? { memberId: cell.memberId } : {}),
    });
    if (isPivotTableGridHeaderRole(cell.role)) {
      headers.push({
        ...(
          cell.fieldId
          && effectiveAxisFieldIds.has(cell.fieldId)
          && (
            cell.role === "rowFieldHeader"
            || cell.role === "columnFieldHeader"
          )
            ? {
                axisField: createPivotTableAxisFieldReadModel(
                  pivotTable,
                  pivotTable.definition,
                  cell.fieldId,
                  engine.getNumericBackend(),
                  resultWindow.sourceFields && resultWindow.sourceMembers
                    ? createPivotTableAxisItemFilterReadModelFromMembers(
                        pivotTable,
                        cell.fieldId,
                        pivotTable.definition.filters.find(
                          (filter): filter is PivotAxisItemFilter => (
                            filter.kind === "axisItems"
                            && filter.fieldId === cell.fieldId
                          ),
                        ),
                        resultWindow.sourceFields,
                        resultWindow.sourceMembers,
                        engine.getNumericBackend(),
                        {
                          dateOrderPreference:
                            engine.getSettings().dateOrderPreference,
                          locale: engine.getLocale(),
                        },
                      )
                    : undefined,
                ),
              }
            : {}
        ),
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
    filters: pivotTable.definition.filters.flatMap((filter) => (
      filter.kind === "items"
        ? [{
            fieldId: filter.fieldId,
            filterId: filter.id,
            isActive: filter.mode !== "exclude" || filter.items.length > 0,
            label: fieldNameById.get(filter.fieldId) ?? filter.fieldId,
          }]
        : []
    )),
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
