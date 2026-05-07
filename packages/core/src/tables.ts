import { normalizeBounds, type RectBounds } from "./bounds";
import { letterToCol } from "./cell-address";
import type { CellCoord, SpreadsheetTable, SpreadsheetTableColumn } from "./types";
import {
  cloneFilterCriterion,
  cloneWorksheetFilterSort,
} from "./worksheet-filters";

const TABLE_NAME_RE = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u;
const A1_CELL_REF_RE = /^\$?[A-Z]+\$?\d+$/i;
const R1C1_CELL_REF_RE = /^R\d+C\d+$/i;
const RESERVED_TABLE_NAMES = new Set(["C", "R"]);
const EXCEL_MAX_COL = 16_383;
const EXCEL_MAX_ROW = 1_048_575;

export interface SpreadsheetTableInput {
  sheetId: string;
  start: CellCoord;
  end?: CellCoord;
  name?: string;
  hasHeaders?: boolean;
}

export function normalizeSpreadsheetTableNameKey(name: string): string {
  return name.trim().toUpperCase();
}

function isA1CellReference(name: string): boolean {
  const match = name.match(/^\$?([A-Z]+)\$?(\d+)$/i);
  if (!match) return false;

  const col = letterToCol(match[1].toUpperCase());
  const row = Number.parseInt(match[2], 10) - 1;
  return col >= 0 && col <= EXCEL_MAX_COL && row >= 0 && row <= EXCEL_MAX_ROW;
}

export function isValidSpreadsheetTableName(name: string): boolean {
  const trimmed = name.trim();
  const key = normalizeSpreadsheetTableNameKey(trimmed);
  return (
    trimmed.length > 0
    && trimmed.length <= 255
    && TABLE_NAME_RE.test(trimmed)
    && !(A1_CELL_REF_RE.test(trimmed) && isA1CellReference(trimmed))
    && !R1C1_CELL_REF_RE.test(trimmed)
    && !RESERVED_TABLE_NAMES.has(key)
  );
}

export function normalizeSpreadsheetTableBounds(
  start: CellCoord,
  end: CellCoord = start,
): RectBounds {
  return normalizeBounds({ start, end });
}

export function createSpreadsheetTableColumnNames(
  count: number,
  requestedNames: readonly (string | undefined)[] = [],
): string[] {
  const names: string[] = [];
  const used = new Set<string>();

  for (let index = 0; index < count; index += 1) {
    const rawName = requestedNames[index]?.trim();
    const baseName = rawName || `Column${index + 1}`;
    let nextName = baseName;
    let suffix = 2;

    while (used.has(nextName.toUpperCase())) {
      nextName = `${baseName}${suffix}`;
      suffix += 1;
    }

    used.add(nextName.toUpperCase());
    names.push(nextName);
  }

  return names;
}

export function createSpreadsheetTableColumns(
  names: readonly string[],
): SpreadsheetTableColumn[] {
  return names.map((name, index) => ({
    id: `column_${index + 1}`,
    name,
    index,
  }));
}

export function cloneSpreadsheetTables(
  tables: Record<string, SpreadsheetTable> | undefined,
): Record<string, SpreadsheetTable> {
  const result: Record<string, SpreadsheetTable> = {};
  for (const [key, table] of Object.entries(tables ?? {})) {
    result[key] = {
      ...table,
      range: {
        start: { ...table.range.start },
        end: { ...table.range.end },
        ...(table.range.sheet ? { sheet: table.range.sheet } : {}),
      },
      columns: table.columns.map((column) => ({ ...column })),
      ...(table.filter
        ? {
            filter: {
              criteria: Object.fromEntries(
                Object.entries(table.filter.criteria).map(([col, criterion]) => [
                  col,
                  cloneFilterCriterion(criterion),
                ]),
              ),
              sort: cloneWorksheetFilterSort(table.filter.sort),
            },
          }
        : {}),
    };
  }
  return result;
}

export function findSpreadsheetTableByName(
  tables: Record<string, SpreadsheetTable>,
  name: string,
): SpreadsheetTable | undefined {
  const key = normalizeSpreadsheetTableNameKey(name);
  return Object.values(tables).find((table) =>
    normalizeSpreadsheetTableNameKey(table.name) === key
  );
}

export function doSpreadsheetTableRangesOverlap(
  left: SpreadsheetTable,
  right: Pick<SpreadsheetTable, "sheetId" | "range">,
): boolean {
  if (left.sheetId !== right.sheetId) return false;

  const leftBounds = normalizeSpreadsheetTableBounds(left.range.start, left.range.end);
  const rightBounds = normalizeSpreadsheetTableBounds(right.range.start, right.range.end);
  return !(
    leftBounds.bottomRight.row < rightBounds.topLeft.row
    || rightBounds.bottomRight.row < leftBounds.topLeft.row
    || leftBounds.bottomRight.col < rightBounds.topLeft.col
    || rightBounds.bottomRight.col < leftBounds.topLeft.col
  );
}
