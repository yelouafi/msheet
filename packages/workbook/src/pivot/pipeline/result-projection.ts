import type {
  PivotMeasure,
  PivotMemberNode,
  PivotMemberReference,
  PivotResult,
  PivotResultCell,
  PivotResultValueRole,
} from "../types";
import { clonePivotMeasure } from "../definition";

type PivotMemberPath = readonly PivotMemberReference[];

export interface PivotResultProjectionInput {
  appendCells(
    target: PivotResultCell[],
    rowPath: PivotMemberPath,
    columnPath: PivotMemberPath,
    role: PivotResultValueRole,
  ): void;
  columnGroupPaths: readonly PivotMemberPath[];
  columnSubtotalPaths: readonly PivotMemberPath[];
  finalizeColumnTree(): readonly PivotMemberNode[];
  finalizeRowTree(): readonly PivotMemberNode[];
  hasColumnFields: boolean;
  hasRowFields: boolean;
  includedRecordCount: number;
  measures: readonly PivotMeasure[];
  orderedColumnPaths: readonly PivotMemberPath[];
  orderedRowPaths: readonly PivotMemberPath[];
  rowGroupPaths: readonly PivotMemberPath[];
  rowSubtotalPaths: readonly PivotMemberPath[];
  sourceRecordCount: number;
}

const EMPTY_MEMBER_PATH: PivotMemberPath = [];

function dedupePivotMemberPaths(
  paths: readonly PivotMemberPath[],
): PivotMemberPath[] {
  const seen = new Set<string>();
  return paths.filter((path) => {
    const key = path[path.length - 1]?.memberId ?? "pivot-member-path:empty";
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

/**
 * Projects ordered, visible base aggregates into the public semantic result.
 *
 * This stage owns result roles and materialized cell coverage. It deliberately
 * runs before post-aggregate value calculations.
 */
export function projectPivotResult({
  appendCells,
  columnGroupPaths,
  columnSubtotalPaths,
  finalizeColumnTree,
  finalizeRowTree,
  hasColumnFields,
  hasRowFields,
  includedRecordCount,
  measures,
  orderedColumnPaths,
  orderedRowPaths,
  rowGroupPaths,
  rowSubtotalPaths,
  sourceRecordCount,
}: PivotResultProjectionInput): PivotResult {
  const cells: PivotResultCell[] = [];
  const baseRole: PivotResultValueRole = hasRowFields || hasColumnFields
    ? "value"
    : "grandTotal";

  for (const rowPath of orderedRowPaths) {
    for (const columnPath of orderedColumnPaths) {
      appendCells(cells, rowPath, columnPath, baseRole);
    }
  }

  for (const rowPath of rowSubtotalPaths) {
    for (const columnPath of orderedColumnPaths) {
      appendCells(cells, rowPath, columnPath, "rowSubtotal");
    }
  }

  for (const columnPath of columnSubtotalPaths) {
    for (const rowPath of orderedRowPaths) {
      appendCells(cells, rowPath, columnPath, "columnSubtotal");
    }
  }

  for (const rowPath of rowSubtotalPaths) {
    for (const columnPath of columnSubtotalPaths) {
      appendCells(cells, rowPath, columnPath, "subtotal");
    }
  }

  if (hasColumnFields) {
    for (const rowPath of rowSubtotalPaths) {
      appendCells(cells, rowPath, EMPTY_MEMBER_PATH, "rowSubtotal");
    }
  }

  if (hasRowFields) {
    for (const columnPath of columnSubtotalPaths) {
      appendCells(cells, EMPTY_MEMBER_PATH, columnPath, "columnSubtotal");
    }
  }

  if (hasRowFields && hasColumnFields) {
    for (const rowPath of orderedRowPaths) {
      appendCells(cells, rowPath, EMPTY_MEMBER_PATH, "rowGrandTotal");
    }
    for (const columnPath of orderedColumnPaths) {
      appendCells(cells, EMPTY_MEMBER_PATH, columnPath, "columnGrandTotal");
    }
  }

  if (hasRowFields || hasColumnFields) {
    appendCells(
      cells,
      EMPTY_MEMBER_PATH,
      EMPTY_MEMBER_PATH,
      "grandTotal",
    );
  }

  const groupCells: PivotResultCell[] = [];
  const groupRowPaths = dedupePivotMemberPaths([
    ...orderedRowPaths,
    ...rowGroupPaths,
    ...rowSubtotalPaths,
    ...(hasRowFields ? [EMPTY_MEMBER_PATH] : []),
  ]);
  const groupColumnPaths = dedupePivotMemberPaths([
    ...orderedColumnPaths,
    ...columnGroupPaths,
    ...columnSubtotalPaths,
    ...(hasColumnFields ? [EMPTY_MEMBER_PATH] : []),
  ]);
  const rowGroupMemberIds = new Set(
    rowGroupPaths.flatMap((path) => {
      const memberId = path[path.length - 1]?.memberId;
      return memberId ? [memberId] : [];
    }),
  );
  const columnGroupMemberIds = new Set(
    columnGroupPaths.flatMap((path) => {
      const memberId = path[path.length - 1]?.memberId;
      return memberId ? [memberId] : [];
    }),
  );
  for (const rowPath of groupRowPaths) {
    for (const columnPath of groupColumnPaths) {
      const rowMemberId = rowPath[rowPath.length - 1]?.memberId;
      const columnMemberId = columnPath[columnPath.length - 1]?.memberId;
      const isRowGroup = rowMemberId
        ? rowGroupMemberIds.has(rowMemberId)
        : false;
      const isColumnGroup = columnMemberId
        ? columnGroupMemberIds.has(columnMemberId)
        : false;
      if (!isRowGroup && !isColumnGroup) continue;
      appendCells(
        groupCells,
        rowPath,
        columnPath,
        isRowGroup && isColumnGroup
          ? "subtotal"
          : isRowGroup
            ? "rowSubtotal"
            : "columnSubtotal",
      );
    }
  }

  return {
    rowTree: finalizeRowTree(),
    columnTree: finalizeColumnTree(),
    measures: measures.map(clonePivotMeasure),
    cells,
    groupCells,
    sourceRecordCount,
    includedRecordCount,
  };
}
