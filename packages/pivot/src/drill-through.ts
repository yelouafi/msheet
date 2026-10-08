import { isError } from "@msheet/core/errors";
import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { PivotTabularLayoutCell } from "./layout";
import { preparePivotComputationInput } from "./pipeline/prepare-input";
import {
  compilePivotRecordFilters,
  createPivotItemKey,
  recordMatchesPivotFilters,
} from "./pipeline/record-filtering";
import { reservePivotCells, type PivotAllocationBudget } from "./allocation";
import type { ResolvedPivotSourceField } from "./source";
import type {
  PivotDefinition,
  PivotResult,
  PivotMemberReference,
  PivotRecord,
  PivotResultCell,
  PivotSemanticCoordinates,
  PivotSourceFieldKind,
} from "./types";
import { arePivotCellValuesEqual, clonePivotCellValue } from "./value";

/** Only the published definition and semantic result enter this domain query. */
export interface PivotDrillThroughReport {
  readonly id: string;
  readonly name: string;
  readonly definition: PivotDefinition;
}

export interface PivotDrillThroughState {
  readonly result: Pick<PivotResult, "cells" | "groupCells"> | null;
}

export type PivotDrillThroughErrorCode =
  | "missingPivotTable"
  | "missingResult"
  | "missingSourceSnapshot"
  | "notValueCell"
  | "emptyValue"
  | "staleResult";

export interface PivotDrillThroughError {
  code: PivotDrillThroughErrorCode;
  message: string;
  pivotTableId?: string;
}

export interface PivotDrillThroughField {
  id: string;
  name: string;
  kind: PivotSourceFieldKind;
}

export interface PivotDrillThroughRecord {
  sourceRow: number;
  values: readonly CellValue[];
}

/** Runtime snapshot of the local rows consumed by a published PivotTable result. */
export interface PivotTableSourceSnapshot {
  sheetId: string;
  fields: readonly ResolvedPivotSourceField[];
  records: readonly PivotRecord[];
  sourceRows: readonly number[];
}

export type PivotDrillThroughResult =
  | {
      ok: true;
      pivotTableId: string;
      measureId: string;
      fields: readonly PivotDrillThroughField[];
      records: readonly PivotDrillThroughRecord[];
    }
  | { ok: false; error: PivotDrillThroughError };

export interface ResolvePivotDrillThroughOptions {
  locale?: string;
  numericBackend: NumericBackend;
  allocation?: PivotAllocationBudget;
}

/**
 * Checks whether a published PivotTable value can be drilled through without
 * preparing the source records or materializing the detail extract.
 */
export function canResolvePivotDrillThrough(
  state: PivotDrillThroughState | undefined,
  sourceSnapshot: PivotTableSourceSnapshot | undefined,
  layoutCell: PivotTabularLayoutCell,
  numericBackend: NumericBackend,
): boolean {
  if (!state?.result || !sourceSnapshot || !layoutCell.coordinates) {
    return false;
  }
  const resultCell = findSemanticResultCell(
    state.result.cells,
    state.result.groupCells,
    layoutCell.coordinates,
    numericBackend,
  );
  return resultCell !== undefined
    && resultCell.sourceRecordCount > 0
    && layoutCell.value !== null
    && !isError(layoutCell.value);
}

/**
 * Resolves the source rows represented by one published PivotTable value.
 * The runtime source snapshot is deliberately used instead of live cells so a
 * manual-refresh PivotTable and its drill-through result cannot disagree.
 */
export function resolvePivotDrillThrough(
  pivotTable: PivotDrillThroughReport,
  state: PivotDrillThroughState | undefined,
  sourceSnapshot: PivotTableSourceSnapshot | undefined,
  layoutCell: PivotTabularLayoutCell,
  options: ResolvePivotDrillThroughOptions,
): PivotDrillThroughResult {
  if (!state?.result) {
    return failure(
      pivotTable.id,
      "missingResult",
      `PivotTable "${pivotTable.name}" does not have a semantic result to inspect.`,
    );
  }
  if (!sourceSnapshot) {
    return failure(
      pivotTable.id,
      "missingSourceSnapshot",
      `PivotTable "${pivotTable.name}" does not have source lineage for its current result.`,
    );
  }
  if (!layoutCell.coordinates) {
    return failure(
      pivotTable.id,
      "notValueCell",
      "Show Details is only available for PivotTable value cells.",
    );
  }

  const resultCell = findSemanticResultCell(
    state.result.cells,
    state.result.groupCells,
    layoutCell.coordinates,
    options.numericBackend,
  );
  if (!resultCell) {
    return failure(
      pivotTable.id,
      "notValueCell",
      "The selected PivotTable cell is not backed by a semantic value.",
    );
  }
  if (
    resultCell.sourceRecordCount <= 0
    || layoutCell.value === null
    || isError(layoutCell.value)
  ) {
    return failure(
      pivotTable.id,
      "emptyValue",
      "The selected PivotTable value has no contributing source rows.",
    );
  }

  const snapshot = sourceSnapshot;
  if (snapshot.records.length !== snapshot.sourceRows.length) {
    return failure(pivotTable.id, "staleResult", "Source row lineage does not match the captured records.");
  }
  // Reserve before preparing filters, lookup keys, or copying result rows.
  // Grouping and source-member allocations are additionally charged by prepare.
  const axisDepth = pivotTable.definition.rowFieldIds.length + pivotTable.definition.columnFieldIds.length;
  reservePivotCells(options.allocation, snapshot.fields.length
    + (state.result.cells.length + state.result.groupCells.length) * (axisDepth + 1)
    + snapshot.records.length * (axisDepth + 1));
  const prepared = preparePivotComputationInput({
    fields: snapshot.fields,
    records: snapshot.records,
    definition: pivotTable.definition,
    ...(options.locale !== undefined ? { locale: options.locale } : {}),
    numericBackend: options.numericBackend,
  }, {allocation: options.allocation});
  const fieldById = new Map(prepared.fields.map((field) => [field.id, field]));
  const recordFilters = compilePivotRecordFilters(
    prepared.definition.filters,
    options.numericBackend,
    options.locale,
  );
  const visibleLeafKeys = createVisibleLeafKeySet(
    state.result.cells,
    prepared.definition.rowFieldIds.length,
    prepared.definition.columnFieldIds.length,
    resultCell.coordinates.measureId,
    options.numericBackend,
  );
  const hasAxes = prepared.definition.rowFieldIds.length > 0
    || prepared.definition.columnFieldIds.length > 0;
  const records: PivotDrillThroughRecord[] = [];

  for (let index = 0; index < prepared.records.length; index += 1) {
    const effectiveRecord = prepared.records[index];
    const sourceRecord = snapshot.records[index];
    const sourceRow = snapshot.sourceRows[index];
    if (!effectiveRecord || !sourceRecord || sourceRow === undefined) continue;
    if (!recordMatchesPivotFilters(
      effectiveRecord,
      recordFilters,
      options.numericBackend,
      fieldById,
      options.locale,
    )) {
      continue;
    }
    if (!recordMatchesCoordinates(
      effectiveRecord,
      resultCell.coordinates,
      options.numericBackend,
    )) {
      continue;
    }
    if (
      hasAxes
      && !visibleLeafKeys.has(createRecordLeafKey(
        effectiveRecord,
        prepared.definition.rowFieldIds,
        prepared.definition.columnFieldIds,
        options.numericBackend,
      ))
    ) {
      continue;
    }
    reservePivotCells(options.allocation, snapshot.fields.length + 1);
    records.push({
      sourceRow,
      values: snapshot.fields.map((field) => (
        clonePivotCellValue(sourceRecord[field.id] ?? null)
      )),
    });
  }

  if (records.length !== resultCell.sourceRecordCount) {
    return failure(
      pivotTable.id,
      "staleResult",
      "The selected value no longer matches its recorded PivotTable lineage.",
    );
  }

  return {
    ok: true,
    pivotTableId: pivotTable.id,
    measureId: resultCell.coordinates.measureId,
    fields: snapshot.fields.map(({ id, name, kind }) => ({ id, name, kind })),
    records,
  };
}

function createVisibleLeafKeySet(
  cells: readonly PivotResultCell[],
  rowDepth: number,
  columnDepth: number,
  measureId: string,
  numericBackend: NumericBackend,
): ReadonlySet<string> {
  return new Set(cells.flatMap((cell) => (
    cell.coordinates.measureId === measureId
      && cell.coordinates.row.length === rowDepth
      && cell.coordinates.column.length === columnDepth
      && cell.sourceRecordCount > 0
      ? [createCoordinatesLeafKey(cell.coordinates, numericBackend)]
      : []
  )));
}

function createCoordinatesLeafKey(
  coordinates: PivotSemanticCoordinates,
  numericBackend: NumericBackend,
): string {
  return createMemberPathKey(
    [...coordinates.row, ...coordinates.column],
    numericBackend,
  );
}

function createRecordLeafKey(
  record: PivotRecord,
  rowFieldIds: readonly string[],
  columnFieldIds: readonly string[],
  numericBackend: NumericBackend,
): string {
  return [...rowFieldIds, ...columnFieldIds].map((fieldId) => {
    const itemKey = createPivotItemKey(record[fieldId] ?? null, numericBackend);
    return `${fieldId.length}:${fieldId}${itemKey.length}:${itemKey}`;
  }).join("");
}

function createMemberPathKey(
  path: readonly PivotMemberReference[],
  numericBackend: NumericBackend,
): string {
  return path.map((member) => {
    const itemKey = createPivotItemKey(member.value, numericBackend);
    return `${member.fieldId.length}:${member.fieldId}${itemKey.length}:${itemKey}`;
  }).join("");
}

function recordMatchesCoordinates(
  record: PivotRecord,
  coordinates: PivotSemanticCoordinates,
  numericBackend: NumericBackend,
): boolean {
  return [...coordinates.row, ...coordinates.column].every((member) => (
    arePivotCellValuesEqual(
      record[member.fieldId] ?? null,
      member.value,
      numericBackend,
    )
  ));
}

function findSemanticResultCell(
  cells: readonly PivotResultCell[],
  groupCells: readonly PivotResultCell[],
  coordinates: PivotSemanticCoordinates,
  numericBackend: NumericBackend,
): PivotResultCell | undefined {
  const matchesCoordinates = (cell: PivotResultCell): boolean => (
    haveSameCoordinates(cell.coordinates, coordinates, numericBackend)
  );
  return cells.find(matchesCoordinates) ?? groupCells.find(matchesCoordinates);
}

function haveSameCoordinates(
  left: PivotSemanticCoordinates,
  right: PivotSemanticCoordinates,
  numericBackend: NumericBackend,
): boolean {
  return left.measureId === right.measureId
    && haveSameMemberPath(left.row, right.row, numericBackend)
    && haveSameMemberPath(left.column, right.column, numericBackend);
}

function haveSameMemberPath(
  left: readonly PivotMemberReference[],
  right: readonly PivotMemberReference[],
  numericBackend: NumericBackend,
): boolean {
  return left.length === right.length && left.every((member, index) => {
    const other = right[index];
    return other !== undefined
      && member.fieldId === other.fieldId
      && arePivotCellValuesEqual(member.value, other.value, numericBackend);
  });
}

function failure(
  pivotTableId: string,
  code: PivotDrillThroughErrorCode,
  message: string,
): PivotDrillThroughResult {
  return { ok: false, error: { code, message, pivotTableId } };
}
