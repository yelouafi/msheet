import type {
  CellCoord,
  CellValue,
  SpreadsheetTable,
} from "@msheet/core/types";
import type { RectBounds } from "@msheet/core/bounds";
import { sheetCellKey } from "@msheet/core/cell-address";
import { SpreadsheetError, ErrorType } from "@msheet/core/errors";
import {
  findSpreadsheetTableByName,
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableTotalRowBounds,
  normalizeSpreadsheetTableNameKey,
} from "@msheet/core/tables";
import type { StructuredReferenceNode } from "@msheet/formula/ast";
import {
  createReferenceValue,
  type FormulaResult,
} from "@msheet/formula/reference-value";

export interface StructuredReferenceContext {
  tables: Record<string, SpreadsheetTable>;
  currentSheetId: string;
  currentCell?: CellCoord;
}

interface StructuredReferenceResult {
  sheetId: string;
  bounds: RectBounds;
}

interface StructuredReferenceFormulaContext extends StructuredReferenceContext {
  getRangeValues(
    sheetId: string,
    startRow: number,
    startCol: number,
    endRow: number,
    endCol: number,
  ): CellValue[][];
}

function findCurrentTable(
  tables: Record<string, SpreadsheetTable>,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): SpreadsheetTable | undefined {
  if (!currentCell) return undefined;

  return Object.values(tables).find((table) => {
    if (table.sheetId !== currentSheetId) return false;
    const bounds = getSpreadsheetTableBounds(table);
    return (
      currentCell.row >= bounds.topLeft.row
      && currentCell.row <= bounds.bottomRight.row
      && currentCell.col >= bounds.topLeft.col
      && currentCell.col <= bounds.bottomRight.col
    );
  });
}

export function resolveStructuredReferenceTable(
  reference: StructuredReferenceNode,
  context: StructuredReferenceContext,
): SpreadsheetTable | undefined {
  return reference.tableName
    ? findSpreadsheetTableByName(context.tables, reference.tableName)
    : findCurrentTable(context.tables, context.currentSheetId, context.currentCell);
}

function resolveColumnIndex(
  table: SpreadsheetTable,
  columnName: string,
): number {
  const key = normalizeSpreadsheetTableNameKey(columnName);
  return table.columns.findIndex((column) =>
    normalizeSpreadsheetTableNameKey(column.name) === key
  );
}

export function structuredReferenceTargetsTableColumns(
  reference: StructuredReferenceNode,
  table: SpreadsheetTable,
  columnNames: readonly string[],
): boolean {
  if (reference.columns.length === 0 || columnNames.length === 0) return false;
  const targetIndexes = new Set(
    columnNames
      .map((columnName) => resolveColumnIndex(table, columnName))
      .filter((index) => index >= 0),
  );
  return reference.columns.some((columnName) => (
    targetIndexes.has(resolveColumnIndex(table, columnName))
  ));
}

function resolveColumnBounds(
  table: SpreadsheetTable,
  baseBounds: RectBounds,
  columnNames: readonly string[],
): RectBounds | SpreadsheetError {
  if (columnNames.length === 0) {
    return baseBounds;
  }

  const indexes = columnNames.map((name) => resolveColumnIndex(table, name));
  if (indexes.some((index) => index < 0)) {
    return new SpreadsheetError(ErrorType.REF);
  }

  const tableBounds = getSpreadsheetTableBounds(table);
  const startIndex = Math.min(...indexes);
  const endIndex = Math.max(...indexes);
  const startCol = tableBounds.topLeft.col + startIndex;
  const endCol = tableBounds.topLeft.col + endIndex;
  if (startCol > baseBounds.bottomRight.col || endCol < baseBounds.topLeft.col) {
    return new SpreadsheetError(ErrorType.REF);
  }

  return {
    topLeft: {
      row: baseBounds.topLeft.row,
      col: Math.max(startCol, baseBounds.topLeft.col),
    },
    bottomRight: {
      row: baseBounds.bottomRight.row,
      col: Math.min(endCol, baseBounds.bottomRight.col),
    },
  };
}

function resolveAreaBounds(
  table: SpreadsheetTable,
  reference: StructuredReferenceNode,
  context: StructuredReferenceContext,
): RectBounds | SpreadsheetError {
  const tableBounds = getSpreadsheetTableBounds(table);
  const area = reference.area ?? "data";

  switch (area) {
    case "all":
      return tableBounds;

    case "data": {
      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      return bodyBounds ?? new SpreadsheetError(ErrorType.REF);
    }

    case "headers":
      if (!table.hasHeaders) return new SpreadsheetError(ErrorType.REF);
      return {
        topLeft: { ...tableBounds.topLeft },
        bottomRight: {
          row: tableBounds.topLeft.row,
          col: tableBounds.bottomRight.col,
        },
      };

    case "totals": {
      const totalBounds = getSpreadsheetTableTotalRowBounds(table);
      return totalBounds ?? new SpreadsheetError(ErrorType.REF);
    }

    case "thisRow": {
      const currentCell = context.currentCell;
      const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (
        !currentCell
        || !bodyBounds
        || currentCell.row < bodyBounds.topLeft.row
        || currentCell.row > bodyBounds.bottomRight.row
      ) {
        return new SpreadsheetError(ErrorType.REF);
      }
      return {
        topLeft: {
          row: currentCell.row,
          col: tableBounds.topLeft.col,
        },
        bottomRight: {
          row: currentCell.row,
          col: tableBounds.bottomRight.col,
        },
      };
    }
  }
}

export function resolveStructuredReferenceBounds(
  reference: StructuredReferenceNode,
  context: StructuredReferenceContext,
): StructuredReferenceResult | SpreadsheetError {
  const table = resolveStructuredReferenceTable(reference, context);
  if (!table) return new SpreadsheetError(ErrorType.REF);

  const areaBounds = resolveAreaBounds(table, reference, context);
  if (areaBounds instanceof SpreadsheetError) return areaBounds;

  const bounds = resolveColumnBounds(table, areaBounds, reference.columns);
  if (bounds instanceof SpreadsheetError) return bounds;

  return {
    sheetId: table.sheetId,
    bounds,
  };
}

export function inspectStructuredReferenceResolution(
  reference: StructuredReferenceNode,
  context: StructuredReferenceContext,
): { table: SpreadsheetTable | undefined; resolves: boolean } {
  const table = resolveStructuredReferenceTable(reference, context);
  return {
    table,
    resolves: !(resolveStructuredReferenceBounds(reference, context) instanceof SpreadsheetError),
  };
}

export function resolveStructuredReferenceFormulaResult(
  reference: StructuredReferenceNode,
  context: StructuredReferenceFormulaContext,
): FormulaResult {
  const resolved = resolveStructuredReferenceBounds(reference, context);
  if (resolved instanceof SpreadsheetError) return resolved;

  const { sheetId, bounds } = resolved;
  return createReferenceValue({
    sheet: sheetId,
    startRow: bounds.topLeft.row,
    startCol: bounds.topLeft.col,
    height: bounds.bottomRight.row - bounds.topLeft.row + 1,
    width: bounds.bottomRight.col - bounds.topLeft.col + 1,
    values: context.getRangeValues(
      sheetId,
      bounds.topLeft.row,
      bounds.topLeft.col,
      bounds.bottomRight.row,
      bounds.bottomRight.col,
    ),
  });
}

export function getStructuredReferenceDependencyKeys(
  reference: StructuredReferenceNode,
  context: StructuredReferenceContext,
): string[] {
  const resolved = resolveStructuredReferenceBounds(reference, context);
  if (resolved instanceof SpreadsheetError) return [];

  const keys: string[] = [];
  const { sheetId, bounds } = resolved;
  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      keys.push(sheetCellKey(sheetId, row, col));
    }
  }
  return keys;
}
