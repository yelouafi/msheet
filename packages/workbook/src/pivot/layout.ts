import type {
  CellCoord,
  CellRange,
  CellSource,
  CellValue,
} from "@msheet/core/types";
import type {
  PivotDefinition,
  PivotFieldId,
  PivotMeasureId,
  PivotMemberId,
  PivotMemberNode,
  PivotMemberReference,
  PivotResult,
  PivotResultCell,
  PivotResultValueRole,
  PivotSemanticCoordinates,
  PivotSourceField,
} from "./types";
import { DEFAULT_PIVOT_GRAND_TOTAL_MODE } from "./types";
import { clonePivotCellValue } from "./value";

export type PivotTabularCellRole =
  | "blank"
  | "rowFieldHeader"
  | "columnFieldHeader"
  | "measureHeader"
  | "rowMember"
  | "columnMember"
  | "grandTotalLabel"
  | PivotResultValueRole;

export const DEFAULT_PIVOT_GRAND_TOTAL_LABEL = "Grand Total";

export interface PivotTabularLayoutCell {
  offset: CellCoord;
  value: CellValue;
  role: PivotTabularCellRole;
  fieldId?: PivotFieldId;
  memberId?: PivotMemberId;
  measureId?: PivotMeasureId;
  coordinates?: PivotSemanticCoordinates;
  source?: CellSource;
}

export interface PivotTabularLayout {
  width: number;
  height: number;
  headerRowCount: number;
  rowHeaderColumnCount: number;
  cells: readonly PivotTabularLayoutCell[];
}

export interface PivotGeneratedRegion {
  sheetId: string;
  anchor: CellCoord;
  range: CellRange;
  width: number;
  height: number;
}

export interface ComputePivotTabularLayoutInput {
  fields: readonly PivotSourceField[];
  definition: PivotDefinition;
  result: PivotResult;
}

interface PivotDataColumn {
  columnPath: readonly PivotMemberReference[];
  measureId: PivotMeasureId;
  measureCaption: string;
  isGrandTotal: boolean;
}

export function computePivotTabularLayout(
  input: ComputePivotTabularLayoutInput,
): PivotTabularLayout {
  const grandTotalMode = input.definition.grandTotalMode
    ?? DEFAULT_PIVOT_GRAND_TOTAL_MODE;
  const showRowGrandTotals = grandTotalMode === "rowsAndColumns"
    || grandTotalMode === "rowsOnly";
  const showColumnGrandTotals = grandTotalMode === "rowsAndColumns"
    || grandTotalMode === "columnsOnly";
  const fieldById = new Map(input.fields.map((field) => [field.id, field]));
  const rowPaths = input.definition.rowFieldIds.length > 0
    ? flattenLeafPaths(input.result.rowTree)
    : [[]];
  const columnPaths = input.definition.columnFieldIds.length > 0
    ? flattenLeafPaths(input.result.columnTree)
    : [[]];
  const rowHeaderColumnCount = Math.max(1, input.definition.rowFieldIds.length);
  const headerRowCount = Math.max(1, input.definition.columnFieldIds.length + 1);
  const bodyRows = [
    ...rowPaths.map((path) => ({ path, isGrandTotal: false })),
    ...(input.definition.rowFieldIds.length > 0 && showColumnGrandTotals
      ? [{ path: [] as readonly PivotMemberReference[], isGrandTotal: true }]
      : []),
  ];
  const columnGroups = [
    ...columnPaths.map((path) => ({ path, isGrandTotal: false })),
    ...(input.definition.columnFieldIds.length > 0 && showRowGrandTotals
      ? [{ path: [] as readonly PivotMemberReference[], isGrandTotal: true }]
      : []),
  ];
  const dataColumns: PivotDataColumn[] = columnGroups.flatMap((group) =>
    input.result.measures.map((measure) => ({
      columnPath: group.path,
      measureId: measure.id,
      measureCaption: measure.caption,
      isGrandTotal: group.isGrandTotal,
    }))
  );
  const width = rowHeaderColumnCount + dataColumns.length;
  const height = headerRowCount + bodyRows.length;
  const cells = createBlankCells(width, height);
  const valueCellByKey = new Map(
    input.result.cells.map((cell) => [createResultCellKey(cell), cell]),
  );

  const bottomHeaderRow = headerRowCount - 1;
  input.definition.rowFieldIds.forEach((fieldId, fieldIndex) => {
    setLayoutCell(cells, width, {
      offset: { row: bottomHeaderRow, col: fieldIndex },
      value: fieldById.get(fieldId)?.name ?? fieldId,
      role: "rowFieldHeader",
      fieldId,
    });
  });

  input.definition.columnFieldIds.forEach((fieldId, fieldIndex) => {
    setLayoutCell(cells, width, {
      offset: {
        row: fieldIndex,
        col: rowHeaderColumnCount - 1,
      },
      value: fieldById.get(fieldId)?.name ?? fieldId,
      role: "columnFieldHeader",
      fieldId,
    });
  });

  dataColumns.forEach((dataColumn, dataColumnIndex) => {
    const col = rowHeaderColumnCount + dataColumnIndex;
    if (dataColumn.isGrandTotal) {
      if (input.definition.columnFieldIds.length > 0) {
        setLayoutCell(cells, width, {
          offset: {
            row: input.definition.columnFieldIds.length - 1,
            col,
          },
          value: DEFAULT_PIVOT_GRAND_TOTAL_LABEL,
          role: "grandTotalLabel",
          measureId: dataColumn.measureId,
        });
      }
    } else {
      dataColumn.columnPath.forEach((member, fieldIndex) => {
        setLayoutCell(cells, width, {
          offset: { row: fieldIndex, col },
          value: member.value,
          role: "columnMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          measureId: dataColumn.measureId,
          ...getPivotMemberCellSource(fieldById.get(member.fieldId)),
        });
      });
    }
    setLayoutCell(cells, width, {
      offset: { row: bottomHeaderRow, col },
      value: dataColumn.measureCaption,
      role: "measureHeader",
      measureId: dataColumn.measureId,
    });
  });

  bodyRows.forEach((bodyRow, bodyRowIndex) => {
    const row = headerRowCount + bodyRowIndex;
    if (bodyRow.isGrandTotal || input.definition.rowFieldIds.length === 0) {
      setLayoutCell(cells, width, {
        offset: { row, col: 0 },
        value: DEFAULT_PIVOT_GRAND_TOTAL_LABEL,
        role: "grandTotalLabel",
      });
    } else {
      bodyRow.path.forEach((member, fieldIndex) => {
        setLayoutCell(cells, width, {
          offset: { row, col: fieldIndex },
          value: member.value,
          role: "rowMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          ...getPivotMemberCellSource(fieldById.get(member.fieldId)),
        });
      });
    }

    dataColumns.forEach((dataColumn, dataColumnIndex) => {
      const resultCell = valueCellByKey.get(createSemanticKey(
        bodyRow.path,
        dataColumn.columnPath,
        dataColumn.measureId,
      ));
      const coordinates = resultCell?.coordinates ?? {
        row: cloneMemberPath(bodyRow.path),
        column: cloneMemberPath(dataColumn.columnPath),
        measureId: dataColumn.measureId,
      };
      setLayoutCell(cells, width, {
        offset: {
          row,
          col: rowHeaderColumnCount + dataColumnIndex,
        },
        value: resultCell?.value ?? null,
        role: resultCell?.role ?? inferResultRole(
          bodyRow.isGrandTotal,
          dataColumn.isGrandTotal,
        ),
        measureId: dataColumn.measureId,
        coordinates,
      });
    });
  });

  return {
    width,
    height,
    headerRowCount,
    rowHeaderColumnCount,
    cells,
  };
}

export function createPivotGeneratedRegion(
  sheetId: string,
  anchor: CellCoord,
  layout: Pick<PivotTabularLayout, "width" | "height">,
): PivotGeneratedRegion {
  return {
    sheetId,
    anchor: { ...anchor },
    range: {
      start: { ...anchor },
      end: {
        row: anchor.row + layout.height - 1,
        col: anchor.col + layout.width - 1,
      },
    },
    width: layout.width,
    height: layout.height,
  };
}

export function clonePivotTabularLayout(
  layout: PivotTabularLayout,
): PivotTabularLayout {
  return {
    ...layout,
    cells: layout.cells.map(clonePivotTabularLayoutCell),
  };
}

export function clonePivotTabularLayoutCell(
  cell: PivotTabularLayoutCell,
): PivotTabularLayoutCell {
  return {
    ...cell,
    offset: { ...cell.offset },
    value: clonePivotCellValue(cell.value),
    ...(cell.source ? { source: { ...cell.source } } : {}),
    ...(cell.coordinates
      ? {
          coordinates: {
            row: cloneMemberPath(cell.coordinates.row),
            column: cloneMemberPath(cell.coordinates.column),
            measureId: cell.coordinates.measureId,
          },
        }
      : {}),
  };
}

function getPivotMemberCellSource(
  field: PivotSourceField | undefined,
): Pick<PivotTabularLayoutCell, "source"> | Record<string, never> {
  if (
    field?.kind !== "date"
    && field?.kind !== "date-time"
    && field?.kind !== "time"
  ) {
    return {};
  }
  return {
    source: {
      kind: "temporal",
      temporalKind: field.kind,
    },
  };
}

export function clonePivotGeneratedRegion(
  region: PivotGeneratedRegion,
): PivotGeneratedRegion {
  return {
    ...region,
    anchor: { ...region.anchor },
    range: {
      start: { ...region.range.start },
      end: { ...region.range.end },
    },
  };
}

function flattenLeafPaths(
  nodes: readonly PivotMemberNode[],
  parentPath: readonly PivotMemberReference[] = [],
): readonly (readonly PivotMemberReference[])[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      {
        fieldId: node.fieldId,
        memberId: node.id,
        value: node.value,
      },
    ];
    return node.children.length > 0
      ? flattenLeafPaths(node.children, path)
      : [path];
  });
}

function createBlankCells(
  width: number,
  height: number,
): PivotTabularLayoutCell[] {
  return Array.from({ length: width * height }, (_, index) => ({
    offset: {
      row: Math.floor(index / width),
      col: index % width,
    },
    value: null,
    role: "blank",
  }));
}

function setLayoutCell(
  cells: PivotTabularLayoutCell[],
  width: number,
  cell: PivotTabularLayoutCell,
): void {
  cells[cell.offset.row * width + cell.offset.col] = cell;
}

function createResultCellKey(cell: PivotResultCell): string {
  return createSemanticKey(
    cell.coordinates.row,
    cell.coordinates.column,
    cell.coordinates.measureId,
  );
}

function createSemanticKey(
  rowPath: readonly PivotMemberReference[],
  columnPath: readonly PivotMemberReference[],
  measureId: PivotMeasureId,
): string {
  return JSON.stringify([
    rowPath.map((member) => member.memberId),
    columnPath.map((member) => member.memberId),
    measureId,
  ]);
}

function cloneMemberPath(
  path: readonly PivotMemberReference[],
): readonly PivotMemberReference[] {
  return path.map((member) => ({
    ...member,
    value: clonePivotCellValue(member.value),
  }));
}

function inferResultRole(
  isGrandTotalRow: boolean,
  isGrandTotalColumn: boolean,
): PivotResultValueRole {
  if (isGrandTotalRow && isGrandTotalColumn) return "grandTotal";
  if (isGrandTotalRow) return "columnGrandTotal";
  if (isGrandTotalColumn) return "rowGrandTotal";
  return "value";
}
