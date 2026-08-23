import { normalizeBounds } from "@msheet/core/bounds";
import {
  isNumericValue,
  numberBackend,
  type NumericBackend,
} from "@msheet/core/numeric";
import {
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
} from "@msheet/core/tables";
import { inferTemporalInputKindFromDisplayFormat } from "@msheet/formula";
import type {
  CellData,
  CellRange,
  CellValue,
  SpreadsheetTable,
} from "@msheet/core/types";
import type {
  PivotFieldId,
  PivotRecord,
  PivotSourceField,
  PivotSourceFieldKind,
} from "./types";
import { cloneValidatedCellValue } from "./value";

export type PivotSourceId = string;

export type PivotRefreshPolicy = "manual" | "onSourceChange";

export const DEFAULT_PIVOT_REFRESH_POLICY: PivotRefreshPolicy = "manual";

interface PivotSourceRefreshOptions {
  /** Missing in legacy snapshots and normalized to manual when cloned. */
  refreshPolicy?: PivotRefreshPolicy;
}

export interface PivotRangeSource extends PivotSourceRefreshOptions {
  id: PivotSourceId;
  kind: "range";
  revision: number;
  sheetId: string;
  range: CellRange;
  fieldIds: readonly PivotFieldId[];
}

export interface PivotTableSource extends PivotSourceRefreshOptions {
  id: PivotSourceId;
  kind: "table";
  revision: number;
  tableId: string;
}

export type PivotSource = PivotRangeSource | PivotTableSource;

export interface CreatePivotRangeSourceInput {
  id: PivotSourceId;
  sheetId: string;
  range: CellRange;
  fieldIds?: readonly PivotFieldId[];
  refreshPolicy?: PivotRefreshPolicy;
}

export interface CreatePivotTableSourceInput {
  id: PivotSourceId;
  tableId: string;
  refreshPolicy?: PivotRefreshPolicy;
}

export interface ResolvedPivotSourceField extends PivotSourceField {
  kind: PivotSourceFieldKind;
  sourceColumn: number;
}

export interface ResolvedPivotSource {
  source: PivotSource;
  sheetId: string;
  fields: readonly ResolvedPivotSourceField[];
  records: readonly PivotRecord[];
  sourceRows: readonly number[];
  headerRow: number | null;
  dataRange: CellRange | null;
}

export interface ResolvePivotSourceOptions {
  grid: { rows: number; cols: number };
  hasSheet(sheetId: string): boolean;
  getTable(tableId: string): SpreadsheetTable | undefined;
  getCellData(sheetId: string, row: number, col: number): CellData | undefined;
  numericBackend?: NumericBackend;
}

export type PivotSourceResolutionErrorCode =
  | "invalidSource"
  | "missingSheet"
  | "missingTable"
  | "invalidRange"
  | "fieldCountMismatch"
  | "emptyHeader"
  | "invalidHeader"
  | "duplicateHeader"
  | "invalidTable";

export class PivotSourceResolutionError extends Error {
  constructor(
    public readonly code: PivotSourceResolutionErrorCode,
    message: string,
    public readonly sourceId?: PivotSourceId,
    public readonly fieldIndex?: number,
  ) {
    super(message);
    this.name = "PivotSourceResolutionError";
  }
}

export function normalizePivotSourceRevision(revision: number | undefined): number {
  return typeof revision === "number" && Number.isInteger(revision) && revision > 0
    ? revision
    : 1;
}

export function normalizePivotRefreshPolicy(
  policy: PivotRefreshPolicy | undefined,
): PivotRefreshPolicy {
  return policy === "onSourceChange" ? policy : DEFAULT_PIVOT_REFRESH_POLICY;
}

export function createPivotRangeSource(
  input: CreatePivotRangeSourceInput,
): PivotRangeSource {
  validateSourceId(input.id);
  if (input.sheetId.length === 0) {
    throw new PivotSourceResolutionError(
      "invalidSource",
      "Pivot range sources require a sheet id.",
      input.id,
    );
  }

  const bounds = normalizeBounds(input.range);
  if (bounds.topLeft.row < 0 || bounds.topLeft.col < 0) {
    throw new PivotSourceResolutionError(
      "invalidRange",
      "Pivot source ranges cannot contain negative coordinates.",
      input.id,
    );
  }

  const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  const fieldIds = input.fieldIds
    ? [...input.fieldIds]
    : Array.from(
        { length: width },
        (_, index) => `${input.id}:field:${index + 1}`,
      );
  validateRangeFieldIds(input.id, fieldIds, width);

  return {
    id: input.id,
    kind: "range",
    revision: 1,
    refreshPolicy: normalizePivotRefreshPolicy(input.refreshPolicy),
    sheetId: input.sheetId,
    range: {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    },
    fieldIds,
  };
}

export function createPivotTableSource(
  input: CreatePivotTableSourceInput,
): PivotTableSource {
  validateSourceId(input.id);
  if (input.tableId.length === 0) {
    throw new PivotSourceResolutionError(
      "invalidSource",
      "Pivot table sources require a table id.",
      input.id,
    );
  }
  return {
    id: input.id,
    kind: "table",
    revision: 1,
    refreshPolicy: normalizePivotRefreshPolicy(input.refreshPolicy),
    tableId: input.tableId,
  };
}

export function resolvePivotSource(
  source: PivotSource,
  options: ResolvePivotSourceOptions,
): ResolvedPivotSource {
  const sourceId = source.id;
  validateSourceId(sourceId);
  if (source.kind === "range") {
    return resolveRangePivotSource(source, options);
  }
  if (source.kind === "table") {
    return resolveTablePivotSource(source, options);
  }
  throw new PivotSourceResolutionError(
    "invalidSource",
    `Pivot source "${sourceId}" has an unsupported source kind.`,
    sourceId,
  );
}

function resolveRangePivotSource(
  source: PivotRangeSource,
  options: ResolvePivotSourceOptions,
): ResolvedPivotSource {
  if (!options.hasSheet(source.sheetId)) {
    throw new PivotSourceResolutionError(
      "missingSheet",
      `Pivot source sheet "${source.sheetId}" does not exist.`,
      source.id,
    );
  }

  const bounds = normalizeBounds(source.range);
  validateBounds(source.id, bounds, options.grid);
  const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  validateRangeFieldIds(source.id, source.fieldIds, width);

  const numericBackend = options.numericBackend ?? numberBackend;
  const firstDataRow = bounds.topLeft.row + 1;
  const dataRange = firstDataRow <= bounds.bottomRight.row
    ? {
        start: { row: firstDataRow, col: bounds.topLeft.col },
        end: { ...bounds.bottomRight },
      }
    : null;
  const sourceRows = dataRange
    ? createInclusiveIndexes(dataRange.start.row, dataRange.end.row)
    : [];
  const fields = source.fieldIds.map((fieldId, index): ResolvedPivotSourceField => {
    const sourceColumn = bounds.topLeft.col + index;
    return {
      id: fieldId,
      kind: resolvePivotSourceFieldKind(
        source.sheetId,
        sourceRows,
        sourceColumn,
        options,
      ),
      ...resolvePivotSourceFieldDisplayFormat(
        source.sheetId,
        sourceRows,
        sourceColumn,
        options,
      ),
      name: resolveRangeHeaderName(
        source,
        index,
        options.getCellData(source.sheetId, bounds.topLeft.row, sourceColumn),
        numericBackend,
      ),
      sourceColumn,
    };
  });
  validateFieldNames(source.id, fields);

  return {
    source: clonePivotSource(source),
    sheetId: source.sheetId,
    fields,
    records: materializeRecords(source.sheetId, fields, sourceRows, options),
    sourceRows,
    headerRow: bounds.topLeft.row,
    dataRange,
  };
}

function resolveTablePivotSource(
  source: PivotTableSource,
  options: ResolvePivotSourceOptions,
): ResolvedPivotSource {
  const table = options.getTable(source.tableId);
  if (!table) {
    throw new PivotSourceResolutionError(
      "missingTable",
      `Pivot source table "${source.tableId}" does not exist.`,
      source.id,
    );
  }
  if (!options.hasSheet(table.sheetId)) {
    throw new PivotSourceResolutionError(
      "missingSheet",
      `Pivot source table sheet "${table.sheetId}" does not exist.`,
      source.id,
    );
  }

  const bounds = getSpreadsheetTableBounds(table);
  validateBounds(source.id, bounds, options.grid);
  const width = bounds.bottomRight.col - bounds.topLeft.col + 1;
  const columns = [...table.columns].sort((left, right) => left.index - right.index);
  if (
    columns.length !== width
    || columns.some((column, index) => column.index !== index || column.id.length === 0)
  ) {
    throw new PivotSourceResolutionError(
      "invalidTable",
      `Pivot source table "${table.id}" has invalid column metadata.`,
      source.id,
    );
  }

  const bodyBounds = getSpreadsheetTableDataBodyBounds(table);
  const sourceRows = bodyBounds
    ? createInclusiveIndexes(bodyBounds.topLeft.row, bodyBounds.bottomRight.row)
    : [];
  const fields = columns.map((column): ResolvedPivotSourceField => ({
    id: column.id,
    kind: resolvePivotSourceFieldKind(
      table.sheetId,
      sourceRows,
      bounds.topLeft.col + column.index,
      options,
    ),
    ...resolvePivotSourceFieldDisplayFormat(
      table.sheetId,
      sourceRows,
      bounds.topLeft.col + column.index,
      options,
    ),
    name: column.name.trim(),
    sourceColumn: bounds.topLeft.col + column.index,
  }));
  validateFieldIds(source.id, fields.map((field) => field.id), "invalidTable");
  validateFieldNames(source.id, fields, "invalidTable");

  return {
    source: clonePivotSource(source),
    sheetId: table.sheetId,
    fields,
    records: materializeRecords(table.sheetId, fields, sourceRows, options),
    sourceRows,
    headerRow: table.hasHeaders ? bounds.topLeft.row : null,
    dataRange: bodyBounds
      ? {
          start: { ...bodyBounds.topLeft },
          end: { ...bodyBounds.bottomRight },
        }
      : null,
  };
}

function materializeRecords(
  sheetId: string,
  fields: readonly ResolvedPivotSourceField[],
  sourceRows: readonly number[],
  options: ResolvePivotSourceOptions,
): readonly PivotRecord[] {
  return sourceRows.map((row): PivotRecord => {
    const record: Record<PivotFieldId, CellValue> = {};
    for (const field of fields) {
      record[field.id] = cloneValidatedCellValue(
        options.getCellData(sheetId, row, field.sourceColumn)?.value ?? null,
      );
    }
    return record;
  });
}

function resolvePivotSourceFieldKind(
  sheetId: string,
  sourceRows: readonly number[],
  sourceColumn: number,
  options: ResolvePivotSourceOptions,
): PivotSourceFieldKind {
  let kind: PivotSourceFieldKind = "blank";
  const numericBackend = options.numericBackend ?? numberBackend;
  for (const row of sourceRows) {
    const nextKind = getPivotSourceCellKind(
      options.getCellData(sheetId, row, sourceColumn),
      numericBackend,
    );
    if (nextKind === "blank") continue;
    if (kind === "blank") {
      kind = nextKind;
      continue;
    }
    if (nextKind !== kind) return "mixed";
  }
  return kind;
}

function resolvePivotSourceFieldDisplayFormat(
  sheetId: string,
  sourceRows: readonly number[],
  sourceColumn: number,
  options: ResolvePivotSourceOptions,
): Pick<PivotSourceField, "displayFormat"> {
  for (const row of sourceRows) {
    const cell = options.getCellData(sheetId, row, sourceColumn);
    if (cell?.value === null || cell?.value === undefined) continue;
    const displayFormat = cell.format?.displayFormat?.trim();
    if (displayFormat) return { displayFormat };
  }
  return {};
}

function getPivotSourceCellKind(
  cell: CellData | undefined,
  numericBackend: NumericBackend,
): PivotSourceFieldKind {
  const value = cell?.value ?? null;
  if (value === null) return "blank";
  if (
    cell?.source?.kind === "temporal"
    && isNumericValue(value)
  ) {
    return cell.source.temporalKind;
  }
  if (isNumericValue(value)) {
    const temporalKind = inferTemporalInputKindFromDisplayFormat(
      cell?.format?.displayFormat,
      numericBackend.toApproxNumber(value),
    );
    return temporalKind ?? "number";
  }
  if (typeof value === "boolean") return "boolean";
  if (typeof value === "string") return "text";
  return "mixed";
}

function resolveRangeHeaderName(
  source: PivotRangeSource,
  fieldIndex: number,
  cell: CellData | undefined,
  numericBackend: NumericBackend,
): string {
  const value = cell?.value ?? null;
  if (value === null || (typeof value === "string" && value.trim().length === 0)) {
    throw new PivotSourceResolutionError(
      "emptyHeader",
      `Pivot source "${source.id}" contains an empty header.`,
      source.id,
      fieldIndex,
    );
  }
  if (isNumericValue(value)) {
    return numericBackend.toCanonicalString(value);
  }
  if (typeof value === "string") return value.trim();
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  throw new PivotSourceResolutionError(
    "invalidHeader",
    `Pivot source "${source.id}" contains an error-valued header.`,
    source.id,
    fieldIndex,
  );
}

function validateSourceId(sourceId: PivotSourceId): void {
  if (sourceId.length === 0) {
    throw new PivotSourceResolutionError(
      "invalidSource",
      "Pivot source ids must not be empty.",
    );
  }
}

function validateRangeFieldIds(
  sourceId: PivotSourceId,
  fieldIds: readonly PivotFieldId[],
  width: number,
): void {
  if (fieldIds.length !== width) {
    throw new PivotSourceResolutionError(
      "fieldCountMismatch",
      `Pivot source "${sourceId}" field count does not match its range width.`,
      sourceId,
    );
  }
  validateFieldIds(sourceId, fieldIds, "invalidSource");
}

function validateFieldIds(
  sourceId: PivotSourceId,
  fieldIds: readonly PivotFieldId[],
  errorCode: "invalidSource" | "invalidTable",
): void {
  const seen = new Set<string>();
  for (let index = 0; index < fieldIds.length; index += 1) {
    const fieldId = fieldIds[index] ?? "";
    if (fieldId.length === 0 || seen.has(fieldId)) {
      throw new PivotSourceResolutionError(
        errorCode,
        `Pivot source "${sourceId}" contains invalid or duplicate field ids.`,
        sourceId,
        index,
      );
    }
    seen.add(fieldId);
  }
}

function validateFieldNames(
  sourceId: PivotSourceId,
  fields: readonly Pick<PivotSourceField, "name">[],
  emptyNameCode: "emptyHeader" | "invalidTable" = "emptyHeader",
): void {
  const seen = new Set<string>();
  for (let index = 0; index < fields.length; index += 1) {
    const name = fields[index]?.name.trim() ?? "";
    if (name.length === 0) {
      throw new PivotSourceResolutionError(
        emptyNameCode,
        `Pivot source "${sourceId}" contains an empty field name.`,
        sourceId,
        index,
      );
    }
    const key = name.toUpperCase();
    if (seen.has(key)) {
      throw new PivotSourceResolutionError(
        emptyNameCode === "invalidTable" ? "invalidTable" : "duplicateHeader",
        `Pivot source "${sourceId}" contains duplicate field name "${name}".`,
        sourceId,
        index,
      );
    }
    seen.add(key);
  }
}

function validateBounds(
  sourceId: PivotSourceId,
  bounds: { topLeft: { row: number; col: number }; bottomRight: { row: number; col: number } },
  grid: { rows: number; cols: number },
): void {
  if (
    bounds.topLeft.row < 0
    || bounds.topLeft.col < 0
    || bounds.bottomRight.row >= grid.rows
    || bounds.bottomRight.col >= grid.cols
  ) {
    throw new PivotSourceResolutionError(
      "invalidRange",
      `Pivot source "${sourceId}" is outside the workbook grid.`,
      sourceId,
    );
  }
}

function createInclusiveIndexes(start: number, end: number): number[] {
  return Array.from({ length: end - start + 1 }, (_, index) => start + index);
}

function clonePivotSource(source: PivotSource): PivotSource {
  return source.kind === "range"
    ? {
        ...source,
        range: {
          start: { ...source.range.start },
          end: { ...source.range.end },
        },
        fieldIds: [...source.fieldIds],
      }
    : { ...source };
}
