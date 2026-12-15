import {isNumericValue} from "@msheet/core/numeric";
import {DISPLAY_FORMAT_DATE, getCellTemporalKind} from "@msheet/formula";
import type {
  CellCoord,
  CellRange,
  CellSource,
  CellValue,
} from "@msheet/core/types";
import type {
  NormalizedPivotDefinition,
  PivotDefinition,
  PivotFieldId,
  PivotMeasureId,
  PivotMemberId,
  PivotMemberNode,
  PivotMemberReference,
  PivotReportLayout,
  PivotResult,
  PivotResultCell,
  PivotResultValueRole,
  PivotSemanticCoordinates,
  PivotSourceField,
} from "./types";
import { normalizePivotDefinition } from "./definition";
import { clonePivotCellValue } from "./value";
import { reservePivotCells, type PivotAllocationBudget } from "./allocation";

export type PivotTabularCellRole =
  | "blank"
  | "rowFieldHeader"
  | "columnFieldHeader"
  | "measureHeader"
  | "rowMember"
  | "columnMember"
  | "subtotalLabel"
  | "grandTotalLabel"
  | PivotResultValueRole;

export const DEFAULT_PIVOT_GRAND_TOTAL_LABEL = "Grand Total";
export const DEFAULT_PIVOT_COMPACT_ROW_HEADER_LABEL = "Row Labels";
export const DEFAULT_PIVOT_SUBTOTAL_LABEL = "Total";

export interface PivotTabularLayoutCell {
  offset: CellCoord;
  value: CellValue;
  role: PivotTabularCellRole;
  displayFormat?: string;
  fieldId?: PivotFieldId;
  hasChildren?: boolean;
  isCollapsed?: boolean;
  memberExpansionAxis?: "row" | "column";
  memberId?: PivotMemberId;
  measureId?: PivotMeasureId;
  indentLevel?: number;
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
  allocation?: PivotAllocationBudget;
  fields: readonly PivotSourceField[];
  definition: PivotDefinition;
  result: PivotResult;
}

interface PivotDataColumn {
  columnPath: readonly PivotMemberReference[];
  displayFormat?: string;
  measureId: PivotMeasureId;
  measureCaption: string;
  isGrandTotal: boolean;
  isSubtotal: boolean;
}

interface PivotAxisLayoutPath {
  path: readonly PivotMemberReference[];
  isGroupHeader: boolean;
  isCollapsed?: boolean;
  isSubtotal: boolean;
}

interface PivotMemberExpansionState {
  hasChildren: true;
  isCollapsed: boolean;
}

export function computePivotTabularLayout(
  input: ComputePivotTabularLayoutInput,
): PivotTabularLayout {
  return computeNormalizedPivotTabularLayout({
    ...input,
    definition: normalizePivotDefinition(input.definition),
  });
}

type NormalizedComputePivotTabularLayoutInput =
  Omit<ComputePivotTabularLayoutInput, "definition"> & {
    definition: NormalizedPivotDefinition;
  };

function computeNormalizedPivotTabularLayout(
  input: NormalizedComputePivotTabularLayoutInput,
): PivotTabularLayout {
  const grandTotalMode = input.definition.grandTotalMode;
  const reportLayout: PivotReportLayout = input.definition.reportLayout;
  const repeatItemLabels = input.definition.repeatItemLabels;
  const showRowGrandTotals = grandTotalMode === "rowsAndColumns"
    || grandTotalMode === "rowsOnly";
  const showColumnGrandTotals = grandTotalMode === "rowsAndColumns"
    || grandTotalMode === "columnsOnly";
  const subtotalFieldIds = new Set(
    input.definition.subtotals
      .filter((rule) => rule.mode === "automatic")
      .map((rule) => rule.fieldId),
  );
  const collapsedRowMemberIds = new Set(
    input.definition.collapsedRowMemberIds,
  );
  const collapsedColumnMemberIds = new Set(
    input.definition.collapsedColumnMemberIds,
  );
  const rowMemberExpansionById = createPivotMemberExpansionStateMap(
    input.result.rowTree,
    collapsedRowMemberIds,
  );
  const columnMemberExpansionById = createPivotMemberExpansionStateMap(
    input.result.columnTree,
    collapsedColumnMemberIds,
  );
  const renderedRowExpansionMemberIds = new Set<PivotMemberId>();
  const renderedColumnExpansionMemberIds = new Set<PivotMemberId>();
  const fieldById = new Map(input.fields.map((field) => [field.id, field]));
  const rowPaths = input.definition.rowFieldIds.length > 0
    ? reportLayout === "tabular"
      ? flattenAxisLayoutPaths(
          input.result.rowTree,
          subtotalFieldIds,
          collapsedRowMemberIds,
        )
      : flattenGroupedRowLayoutPaths(
          input.result.rowTree,
          subtotalFieldIds,
          collapsedRowMemberIds,
        )
    : input.definition.measures.length > 0
      ? [{ path: [], isGroupHeader: false, isSubtotal: false }]
      : [];
  const columnPaths = input.definition.columnFieldIds.length > 0
    ? flattenAxisLayoutPaths(
        input.result.columnTree,
        subtotalFieldIds,
        collapsedColumnMemberIds,
      )
    : [{ path: [], isGroupHeader: false, isSubtotal: false }];
  const rowHeaderColumnCount = reportLayout === "compact"
    ? 1
    : Math.max(1, input.definition.rowFieldIds.length);
  const headerRowCount = Math.max(1, input.definition.columnFieldIds.length + 1);
  const bodyRows = [
    ...rowPaths.map((rowPath) => ({
      ...rowPath,
      isGrandTotal: false,
    })),
    ...(input.definition.rowFieldIds.length > 0 && showColumnGrandTotals
      ? [{
          path: [] as readonly PivotMemberReference[],
          isGroupHeader: false,
          isGrandTotal: true,
          isSubtotal: false,
        }]
      : []),
  ];
  const columnGroups = [
    ...columnPaths.map((columnPath) => ({
      ...columnPath,
      isGrandTotal: false,
    })),
    ...(input.definition.columnFieldIds.length > 0 && showRowGrandTotals
      ? [{
          path: [] as readonly PivotMemberReference[],
          isGroupHeader: false,
          isGrandTotal: true,
          isSubtotal: false,
        }]
      : []),
  ];
  const dataColumns: PivotDataColumn[] = columnGroups.flatMap((group) =>
    input.result.measures.map((measure) => ({
      columnPath: group.path,
      ...(measure.displayFormat
        ? { displayFormat: measure.displayFormat }
        : {}),
      measureId: measure.id,
      measureCaption: measure.caption,
      isGrandTotal: group.isGrandTotal,
      isSubtotal: group.isSubtotal,
    }))
  );
  const width = rowHeaderColumnCount + dataColumns.length;
  const height = headerRowCount + bodyRows.length;
  reservePivotCells(input.allocation, width * height);
  const cells = createBlankCells(width, height);
  const valueCellByKey = new Map(
    [...input.result.cells, ...input.result.groupCells]
      .map((cell) => [createResultCellKey(cell), cell]),
  );

  const bottomHeaderRow = headerRowCount - 1;
  if (
    reportLayout === "compact"
    && input.definition.rowFieldIds.length > 0
  ) {
    setLayoutCell(cells, width, {
      offset: { row: bottomHeaderRow, col: 0 },
      value: DEFAULT_PIVOT_COMPACT_ROW_HEADER_LABEL,
      role: "rowFieldHeader",
      fieldId: input.definition.rowFieldIds[0],
    });
  } else {
    input.definition.rowFieldIds.forEach((fieldId, fieldIndex) => {
      setLayoutCell(cells, width, {
        offset: { row: bottomHeaderRow, col: fieldIndex },
        value: fieldById.get(fieldId)?.name ?? fieldId,
        role: "rowFieldHeader",
        fieldId,
      });
    });
  }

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
        const isSubtotalLabel = dataColumn.isSubtotal
          && fieldIndex === dataColumn.columnPath.length - 1;
        setLayoutCell(cells, width, {
          offset: { row: fieldIndex, col },
          value: isSubtotalLabel
            ? createPivotSubtotalLabel(
                getPivotMemberLayoutValue(member, fieldById),
              )
            : getPivotMemberLayoutValue(member, fieldById),
          role: isSubtotalLabel ? "subtotalLabel" : "columnMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          measureId: dataColumn.measureId,
          ...(columnMemberExpansionById.has(member.memberId)
            ? { indentLevel: 2 }
            : {}),
          ...takePivotMemberExpansionProperties(
            member.memberId,
            columnMemberExpansionById,
            renderedColumnExpansionMemberIds,
            "column",
          ),
          ...getPivotMemberCellFormat(fieldById.get(member.fieldId), member.value),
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
    } else if (reportLayout === "compact") {
      const member = bodyRow.path[bodyRow.path.length - 1];
      if (member) {
        const isSubtotalLabel = bodyRow.isSubtotal;
        setLayoutCell(cells, width, {
          offset: { row, col: 0 },
          value: isSubtotalLabel
            ? createPivotSubtotalLabel(
                getPivotMemberLayoutValue(member, fieldById),
              )
            : getPivotMemberLayoutValue(member, fieldById),
          role: isSubtotalLabel ? "subtotalLabel" : "rowMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          indentLevel: Math.max(
            0,
            bodyRow.path.length - 1
              + (rowMemberExpansionById.size > 0 ? 2 : 0),
          ),
          ...takePivotMemberExpansionProperties(
            member.memberId,
            rowMemberExpansionById,
            renderedRowExpansionMemberIds,
            "row",
          ),
          ...getPivotMemberCellFormat(fieldById.get(member.fieldId), member.value),
        });
      }
    } else if (reportLayout === "outline") {
      const member = bodyRow.path[bodyRow.path.length - 1];
      if (member) {
        const isSubtotalLabel = bodyRow.isSubtotal;
        setLayoutCell(cells, width, {
          offset: { row, col: bodyRow.path.length - 1 },
          value: isSubtotalLabel
            ? createPivotSubtotalLabel(
                getPivotMemberLayoutValue(member, fieldById),
              )
            : getPivotMemberLayoutValue(member, fieldById),
          role: isSubtotalLabel ? "subtotalLabel" : "rowMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          ...(rowMemberExpansionById.has(member.memberId)
            ? { indentLevel: 2 }
            : {}),
          ...takePivotMemberExpansionProperties(
            member.memberId,
            rowMemberExpansionById,
            renderedRowExpansionMemberIds,
            "row",
          ),
          ...getPivotMemberCellFormat(fieldById.get(member.fieldId), member.value),
        });
      }
    } else {
      bodyRow.path.forEach((member, fieldIndex) => {
        const isSubtotalLabel = bodyRow.isSubtotal
          && fieldIndex === bodyRow.path.length - 1;
        const previousBodyRow = bodyRows[bodyRowIndex - 1];
        const isRepeatedAncestorLabel = (
          !repeatItemLabels
          && !bodyRow.isSubtotal
          && fieldIndex < bodyRow.path.length - 1
          && previousBodyRow?.path[fieldIndex]?.memberId === member.memberId
        );
        if (isRepeatedAncestorLabel) return;
        setLayoutCell(cells, width, {
          offset: { row, col: fieldIndex },
          value: isSubtotalLabel
            ? createPivotSubtotalLabel(
                getPivotMemberLayoutValue(member, fieldById),
              )
            : getPivotMemberLayoutValue(member, fieldById),
          role: isSubtotalLabel ? "subtotalLabel" : "rowMember",
          fieldId: member.fieldId,
          memberId: member.memberId,
          ...(rowMemberExpansionById.has(member.memberId)
            ? { indentLevel: 2 }
            : {}),
          ...takePivotMemberExpansionProperties(
            member.memberId,
            rowMemberExpansionById,
            renderedRowExpansionMemberIds,
            "row",
          ),
          ...getPivotMemberCellFormat(fieldById.get(member.fieldId), member.value),
        });
      });
    }

    dataColumns.forEach((dataColumn, dataColumnIndex) => {
      if (bodyRow.isGroupHeader) return;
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
          bodyRow.isSubtotal,
          dataColumn.isSubtotal,
        ),
        ...(dataColumn.displayFormat
          ? { displayFormat: dataColumn.displayFormat }
          : {}),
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

function getPivotMemberCellFormat(
  field: PivotSourceField | undefined,
  value: CellValue,
): Pick<PivotTabularLayoutCell, "displayFormat"> {
  if (!field?.dateGrouping && !field?.manualGrouping) {
    return field?.displayFormat ? {displayFormat: field.displayFormat} : {};
  }
  // Group labels keep their own spelling. Manual groups retain the source
  // field's temporal format, including custom dates and date-time components.
  if (!isNumericValue(value)) return {};
  const kind = getCellTemporalKind({value, format: {displayFormat: field.displayFormat}}, {elapsed: "number"})
    ?? (field.displayFormat === undefined && (field.kind === "date" || field.kind === "date-time" || field.kind === "time") ? field.kind : undefined);
  return kind ? {displayFormat: field.manualGrouping ? field.displayFormat ?? DISPLAY_FORMAT_DATE
    : kind === "time" ? field.displayFormat : DISPLAY_FORMAT_DATE} : {};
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

function flattenAxisLayoutPaths(
  nodes: readonly PivotMemberNode[],
  subtotalFieldIds: ReadonlySet<string>,
  collapsedMemberIds: ReadonlySet<PivotMemberId>,
  parentPath: readonly PivotMemberReference[] = [],
): readonly PivotAxisLayoutPath[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      {
        fieldId: node.fieldId,
        memberId: node.id,
        memberKey: node.memberKey,
        value: node.value,
        displayValue: node.displayValue,
      },
    ];
    if (node.children.length === 0) {
      return [{ path, isGroupHeader: false, isSubtotal: false }];
    }
    if (collapsedMemberIds.has(node.id)) {
      return [{
        path,
        isCollapsed: true,
        isGroupHeader: false,
        isSubtotal: subtotalFieldIds.has(node.fieldId),
      }];
    }
    const children = flattenAxisLayoutPaths(
      node.children,
      subtotalFieldIds,
      collapsedMemberIds,
      path,
    );
    return subtotalFieldIds.has(node.fieldId)
      ? [...children, { path, isGroupHeader: false, isSubtotal: true }]
      : children;
  });
}

function flattenGroupedRowLayoutPaths(
  nodes: readonly PivotMemberNode[],
  subtotalFieldIds: ReadonlySet<string>,
  collapsedMemberIds: ReadonlySet<PivotMemberId>,
  parentPath: readonly PivotMemberReference[] = [],
): readonly PivotAxisLayoutPath[] {
  return nodes.flatMap((node) => {
    const path = [
      ...parentPath,
      {
        fieldId: node.fieldId,
        memberId: node.id,
        memberKey: node.memberKey,
        value: node.value,
        displayValue: node.displayValue,
      },
    ];
    if (node.children.length === 0) {
      return [{ path, isGroupHeader: false, isSubtotal: false }];
    }
    const isSubtotal = subtotalFieldIds.has(node.fieldId);
    if (collapsedMemberIds.has(node.id)) {
      return [{
        path,
        isCollapsed: true,
        isGroupHeader: false,
        isSubtotal,
      }];
    }
    return [
      {
        path,
        isGroupHeader: !isSubtotal,
        isSubtotal,
      },
      ...flattenGroupedRowLayoutPaths(
        node.children,
        subtotalFieldIds,
        collapsedMemberIds,
        path,
      ),
    ];
  });
}

function createPivotMemberExpansionStateMap(
  nodes: readonly PivotMemberNode[],
  collapsedMemberIds: ReadonlySet<PivotMemberId>,
): ReadonlyMap<PivotMemberId, PivotMemberExpansionState> {
  const result = new Map<PivotMemberId, PivotMemberExpansionState>();
  const visit = (members: readonly PivotMemberNode[]): void => {
    for (const member of members) {
      if (member.children.length > 0) {
        result.set(member.id, {
          hasChildren: true,
          isCollapsed: collapsedMemberIds.has(member.id),
        });
        visit(member.children);
      }
    }
  };
  visit(nodes);
  return result;
}

function takePivotMemberExpansionProperties(
  memberId: PivotMemberId,
  expansionById: ReadonlyMap<PivotMemberId, PivotMemberExpansionState>,
  renderedMemberIds: Set<PivotMemberId>,
  axis: "row" | "column",
): Pick<
  PivotTabularLayoutCell,
  "hasChildren" | "isCollapsed" | "memberExpansionAxis"
> | Record<string, never> {
  const expansion = expansionById.get(memberId);
  if (!expansion || renderedMemberIds.has(memberId)) return {};
  renderedMemberIds.add(memberId);
  return {
    hasChildren: true,
    isCollapsed: expansion.isCollapsed,
    memberExpansionAxis: axis,
  };
}

function getPivotMemberLayoutValue(
  member: PivotMemberReference,
  _fieldById: ReadonlyMap<PivotFieldId, PivotSourceField>,
): CellValue {
  return member.displayValue;
}

function createPivotSubtotalLabel(value: CellValue): string {
  if (value === null || (typeof value === "string" && value.length === 0)) {
    return DEFAULT_PIVOT_SUBTOTAL_LABEL;
  }
  if (typeof value === "object" && "type" in value) {
    return DEFAULT_PIVOT_SUBTOTAL_LABEL;
  }
  if (typeof value === "object" && "value" in value) {
    return `${String(value.value)} ${DEFAULT_PIVOT_SUBTOTAL_LABEL}`;
  }
  return `${String(value)} ${DEFAULT_PIVOT_SUBTOTAL_LABEL}`;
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
    displayValue: clonePivotCellValue(member.displayValue),
  }));
}

function inferResultRole(
  isGrandTotalRow: boolean,
  isGrandTotalColumn: boolean,
  isSubtotalRow: boolean,
  isSubtotalColumn: boolean,
): PivotResultValueRole {
  if (isSubtotalRow && isSubtotalColumn) return "subtotal";
  if (isSubtotalRow) return "rowSubtotal";
  if (isSubtotalColumn) return "columnSubtotal";
  if (isGrandTotalRow && isGrandTotalColumn) return "grandTotal";
  if (isGrandTotalRow) return "columnGrandTotal";
  if (isGrandTotalColumn) return "rowGrandTotal";
  return "value";
}
