import {
  areBoundsEqual,
  isCoordInBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { coordToLabel } from "@msheet/core/cell-address";
import { findNamedRangeForBounds } from "@msheet/core/named-ranges";
import {
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableFilterBounds,
} from "@msheet/core/tables";
import type { CellCoord, NamedRange, SpreadsheetTable } from "@msheet/core/types";
import { getFormulaInputParts } from "./input";
import { serializeSheetName } from "./sheet-names";

export interface FormulaReferenceSpan {
  start: number;
  end: number;
}

export interface FormulaReferenceSelection {
  start: number;
  end: number;
}

export interface FormulaReferenceEditState {
  anchor: CellCoord | null;
  current: CellCoord | null;
  sheetId: string | null;
  refStart: number;
  refLength: number;
}

export interface FormulaReferenceEditResult {
  value: string;
  cursor: number;
  refStart: number;
  refLength: number;
}

export interface FormulaReferenceStateEditResult extends FormulaReferenceEditResult {
  referenceState: FormulaReferenceEditState;
}

export interface FormulaReferenceLabelContext {
  sheets: Record<string, { name: string }>;
  namedRanges?: Record<string, NamedRange>;
  tables?: Record<string, SpreadsheetTable>;
  editingSheetId?: string | null;
  editingCell?: CellCoord | null;
}

interface InsertFormulaReferenceOptions {
  value: string;
  label: string;
  selectionStart: number;
  selectionEnd?: number;
  activeReference?: FormulaReferenceSpan | null;
  ensureFormulaPrefix?: boolean;
  replaceNonFormulaValue?: boolean;
}

interface StartFormulaReferenceEditOptions extends Omit<InsertFormulaReferenceOptions, "activeReference"> {
  target: CellCoord;
  current?: CellCoord;
  sheetId: string;
  activeState?: FormulaReferenceEditState | null;
}

interface ReplaceFormulaReferenceEditOptions {
  value: string;
  label: string;
  state: FormulaReferenceEditState;
  current?: CellCoord;
}

interface TableColumnReference {
  table: SpreadsheetTable;
  columnIndex: number;
  tableBounds: RectBounds;
  dataBodyBounds: RectBounds | null;
}

export function isFormulaReferenceInput(value: string): boolean {
  const trimmed = value.trim();
  return trimmed.startsWith("=") || trimmed.startsWith("+");
}

export function createInactiveFormulaReferenceEditState(): FormulaReferenceEditState {
  return {
    anchor: null,
    current: null,
    sheetId: null,
    refStart: 0,
    refLength: 0,
  };
}

export function getFormulaReferenceEditSpan(
  state: FormulaReferenceEditState | null | undefined,
): FormulaReferenceSpan | null {
  if (!state?.anchor) return null;
  return {
    start: state.refStart,
    end: state.refStart + state.refLength,
  };
}

export function normalizeFormulaReferenceSelection(
  value: string,
  selection: FormulaReferenceSelection,
): FormulaReferenceSelection {
  const parts = getFormulaInputParts(value);
  if (!parts) return selection;

  const expressionStart = parts.prefixIndex + 1;
  return {
    start: Math.max(selection.start, expressionStart),
    end: Math.max(selection.end, expressionStart),
  };
}

function getColumnBounds(bounds: RectBounds, col: number): RectBounds {
  return {
    topLeft: {
      row: bounds.topLeft.row,
      col,
    },
    bottomRight: {
      row: bounds.bottomRight.row,
      col,
    },
  };
}

function findTableColumnReference(
  tables: Record<string, SpreadsheetTable> | undefined,
  sheetId: string,
  coord: CellCoord,
): TableColumnReference | null {
  for (const table of Object.values(tables ?? {})) {
    if (table.sheetId !== sheetId) continue;

    const tableBounds = getSpreadsheetTableBounds(table);
    if (!isCoordInBounds(tableBounds, coord)) continue;

    const columnIndex = coord.col - tableBounds.topLeft.col;
    if (columnIndex < 0 || columnIndex >= table.columns.length) continue;

    return {
      table,
      columnIndex,
      tableBounds,
      dataBodyBounds: getSpreadsheetTableDataBodyBounds(table),
    };
  }

  return null;
}

function findEditingTableReference(
  context: FormulaReferenceLabelContext,
): TableColumnReference | null {
  if (!context.editingSheetId || !context.editingCell) return null;
  return findTableColumnReference(
    context.tables,
    context.editingSheetId,
    context.editingCell,
  );
}

function isStructuredReferenceSpecifier(value: string): boolean {
  const specifier = value.trim().replace(/\s+/g, "").toUpperCase();
  return (
    specifier === "#ALL"
    || specifier === "#DATA"
    || specifier === "#HEADERS"
    || specifier === "#TOTALS"
    || specifier === "#THISROW"
  );
}

function getStructuredReferenceColumnName(columnName: string): string | null {
  const trimmed = columnName.trim();
  if (
    trimmed === ""
    || trimmed.includes("[")
    || trimmed.includes("]")
    || trimmed.startsWith("@")
    || isStructuredReferenceSpecifier(trimmed)
  ) {
    return null;
  }

  return trimmed;
}

function canUseSimpleCurrentRowReference(columnName: string): boolean {
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(columnName);
}

function canUseExplicitTableName(tableName: string): boolean {
  return /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(tableName.trim());
}

function formatStructuredColumnReference(
  table: SpreadsheetTable,
  columnIndex: number,
  editingTable: TableColumnReference | null,
): string | null {
  const columnName = getStructuredReferenceColumnName(table.columns[columnIndex]?.name ?? "");
  if (!columnName) return null;

  const columnRef = `[${columnName}]`;
  if (editingTable?.table.id === table.id) return columnRef;
  if (!canUseExplicitTableName(table.name)) return null;

  return `${table.name}${columnRef}`;
}

function formatCurrentRowStructuredReference(
  columnName: string,
): string | null {
  const structuredColumnName = getStructuredReferenceColumnName(columnName);
  if (!structuredColumnName) return null;

  return canUseSimpleCurrentRowReference(structuredColumnName)
    ? `[@${structuredColumnName}]`
    : `[@[${structuredColumnName}]]`;
}

function getStructuredSingleCellReferenceLabel(
  coord: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string | null {
  const target = findTableColumnReference(context.tables, refSheetId, coord);
  if (!target) return null;

  const editingTable = findEditingTableReference(context);
  const editingCell = context.editingCell;
  const isSameTable = editingTable?.table.id === target.table.id;
  const isEditingBodyRow = editingTable?.dataBodyBounds && editingCell
    ? isCoordInBounds(editingTable.dataBodyBounds, editingCell)
    : false;
  const isTargetBodyCell = target.dataBodyBounds
    ? isCoordInBounds(target.dataBodyBounds, coord)
    : false;

  if (
    isSameTable
    && isEditingBodyRow
    && isTargetBodyCell
    && editingCell?.row === coord.row
  ) {
    return formatCurrentRowStructuredReference(
      target.table.columns[target.columnIndex]?.name ?? "",
    );
  }

  if (target.table.hasHeaders && coord.row === target.tableBounds.topLeft.row) {
    return formatStructuredColumnReference(target.table, target.columnIndex, editingTable);
  }

  return null;
}

function getStructuredRangeReferenceLabel(
  anchor: CellCoord,
  end: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string | null {
  const rangeBounds = normalizeBounds({ start: anchor, end });
  if (rangeBounds.topLeft.col !== rangeBounds.bottomRight.col) return null;

  const target = findTableColumnReference(context.tables, refSheetId, rangeBounds.topLeft);
  if (!target || target.columnIndex >= target.table.columns.length) return null;

  const col = target.tableBounds.topLeft.col + target.columnIndex;
  const dataColumnBounds = target.dataBodyBounds
    ? getColumnBounds(target.dataBodyBounds, col)
    : null;
  const filterColumnBounds = getColumnBounds(
    getSpreadsheetTableFilterBounds(target.table),
    col,
  );

  const isFullColumnRange =
    (dataColumnBounds ? areBoundsEqual(rangeBounds, dataColumnBounds) : false)
    || areBoundsEqual(rangeBounds, filterColumnBounds);
  if (!isFullColumnRange) return null;

  return formatStructuredColumnReference(
    target.table,
    target.columnIndex,
    findEditingTableReference(context),
  );
}

export function buildFormulaReferenceLabel(
  coord: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string {
  const namedRange = findNamedRangeForBounds(
    context.namedRanges ?? {},
    refSheetId,
    coord,
    coord,
    context.editingSheetId,
  );
  if (namedRange) return namedRange.name;

  const structuredReference = getStructuredSingleCellReferenceLabel(coord, refSheetId, context);
  if (structuredReference) return structuredReference;

  const label = coordToLabel(coord);
  if (context.editingSheetId && refSheetId !== context.editingSheetId) {
    const sheet = context.sheets[refSheetId];
    return sheet ? `${serializeSheetName(sheet.name)}!${label}` : label;
  }

  return label;
}

export function buildFormulaRangeReferenceLabel(
  anchor: CellCoord,
  end: CellCoord,
  refSheetId: string,
  context: FormulaReferenceLabelContext,
): string {
  const namedRange = findNamedRangeForBounds(
    context.namedRanges ?? {},
    refSheetId,
    anchor,
    end,
    context.editingSheetId,
  );
  if (namedRange) return namedRange.name;

  const structuredReference = getStructuredRangeReferenceLabel(anchor, end, refSheetId, context);
  if (structuredReference) return structuredReference;

  const sheet = context.sheets[refSheetId];
  const prefix =
    context.editingSheetId && refSheetId !== context.editingSheetId && sheet
      ? `${serializeSheetName(sheet.name)}!`
      : "";
  return `${prefix}${coordToLabel(anchor)}:${coordToLabel(end)}`;
}

function clamp(value: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, value));
}

function replaceReferenceAtSpan(
  value: string,
  label: string,
  start: number,
  end: number,
): FormulaReferenceEditResult {
  const refStart = clamp(start, 0, value.length);
  const refEnd = clamp(end, refStart, value.length);
  const nextValue = `${value.slice(0, refStart)}${label}${value.slice(refEnd)}`;
  const cursor = refStart + label.length;

  return {
    value: nextValue,
    cursor,
    refStart,
    refLength: label.length,
  };
}

export function insertFormulaReference(
  options: InsertFormulaReferenceOptions,
): FormulaReferenceEditResult {
  if (options.activeReference) {
    return replaceReferenceAtSpan(
      options.value,
      options.label,
      options.activeReference.start,
      options.activeReference.end,
    );
  }

  let value = options.value;
  let selectionStart = clamp(options.selectionStart, 0, value.length);
  let selectionEnd = clamp(options.selectionEnd ?? selectionStart, selectionStart, value.length);

  if (options.ensureFormulaPrefix && !getFormulaInputParts(value)) {
    if (options.replaceNonFormulaValue) {
      value = "=";
      selectionStart = 1;
      selectionEnd = 1;
    } else {
      value = `=${value}`;
      selectionStart += 1;
      selectionEnd += 1;
    }
  }

  let refStart = selectionStart;
  if (selectionStart === selectionEnd) {
    const before = value.slice(0, selectionStart);
    const partialMatch = before.match(/[\w$]*$/);
    const partialLength = partialMatch ? partialMatch[0].length : 0;
    refStart = selectionStart - partialLength;
  }

  return replaceReferenceAtSpan(value, options.label, refStart, selectionEnd);
}

export function replaceFormulaReference(
  value: string,
  label: string,
  activeReference: FormulaReferenceSpan,
): FormulaReferenceEditResult {
  return replaceReferenceAtSpan(value, label, activeReference.start, activeReference.end);
}

export function startFormulaReferenceEdit(
  options: StartFormulaReferenceEditOptions,
): FormulaReferenceStateEditResult {
  const edit = insertFormulaReference({
    value: options.value,
    label: options.label,
    selectionStart: options.selectionStart,
    selectionEnd: options.selectionEnd,
    activeReference: getFormulaReferenceEditSpan(options.activeState),
    ensureFormulaPrefix: options.ensureFormulaPrefix,
    replaceNonFormulaValue: options.replaceNonFormulaValue,
  });

  return {
    ...edit,
    referenceState: {
      anchor: { ...options.target },
      current: options.current ? { ...options.current } : { ...options.target },
      sheetId: options.sheetId,
      refStart: edit.refStart,
      refLength: edit.refLength,
    },
  };
}

export function replaceFormulaReferenceEdit(
  options: ReplaceFormulaReferenceEditOptions,
): FormulaReferenceStateEditResult | null {
  const span = getFormulaReferenceEditSpan(options.state);
  if (!span) return null;

  const edit = replaceFormulaReference(options.value, options.label, span);
  return {
    ...edit,
    referenceState: {
      ...options.state,
      current: options.current ? { ...options.current } : options.state.current,
      refStart: edit.refStart,
      refLength: edit.refLength,
    },
  };
}
