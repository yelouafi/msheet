import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { PivotTableResultState } from "./report";
import type {
  PivotMemberReference,
  PivotResultCell,
  PivotSemanticCoordinates,
} from "./types";
import {
  arePivotCellValuesEqual,
  clonePivotCellValue,
} from "./value";

export interface PivotDataQueryItem {
  field: string;
  item: CellValue;
}

export interface PivotDataQuery {
  dataField: string;
  items?: readonly PivotDataQueryItem[];
}

export type PivotDataQueryErrorCode =
  | "missingPivotTable"
  | "missingResult"
  | "unknownDataField"
  | "ambiguousDataField"
  | "unknownField"
  | "ambiguousField"
  | "duplicateField"
  | "unknownItem"
  | "missingValue"
  | "ambiguousValue";

export interface PivotDataQueryError {
  code: PivotDataQueryErrorCode;
  message: string;
  pivotTableId?: string;
  field?: string;
}

export type PivotDataQueryResult =
  | {
      ok: true;
      pivotTableId: string;
      measureId: string;
      coordinates: PivotSemanticCoordinates;
      value: CellValue;
    }
  | {
      ok: false;
      error: PivotDataQueryError;
    };

export interface ResolvePivotDataQueryOptions {
  locale?: string;
  numericBackend: NumericBackend;
}

/**
 * Resolves a PivotTable value from semantic result coordinates.
 *
 * Presentation layout and generated worksheet positions deliberately do not
 * participate in this query. A coordinate remains addressable while its
 * semantic members remain in the result, including when their hierarchy is
 * collapsed in the projected layout.
 */
export function resolvePivotDataQuery(
  state: PivotTableResultState,
  query: PivotDataQuery,
  options: ResolvePivotDataQueryOptions,
): PivotDataQueryResult {
  const result = state.result;
  if (!result || !state.sourceFields) {
    return failure(
      state.pivotTableId,
      "missingResult",
      "The PivotTable does not have a semantic result to query.",
    );
  }

  const measureMatches = result.measures.filter((measure) => (
    namesEqual(measure.caption, query.dataField, options.locale)
  ));
  const measures = measureMatches.length > 0
    ? measureMatches
    : result.measures.filter((measure) => {
        const sourceField = state.sourceFields?.find(
          (field) => field.id === measure.sourceFieldId,
        );
        return sourceField
          ? namesEqual(sourceField.name, query.dataField, options.locale)
          : false;
      });
  if (measures.length === 0) {
    return failure(
      state.pivotTableId,
      "unknownDataField",
      `PivotTable data field "${query.dataField}" does not exist.`,
    );
  }
  if (measures.length > 1) {
    return failure(
      state.pivotTableId,
      "ambiguousDataField",
      `PivotTable data field "${query.dataField}" identifies more than one value field.`,
    );
  }

  const measure = measures[0]!;
  const semanticCells = [...result.cells, ...result.groupCells];
  const axisFieldIds = new Set(
    semanticCells.flatMap((cell) => (
      [...cell.coordinates.row, ...cell.coordinates.column]
        .map((member) => member.fieldId)
    )),
  );
  const itemByFieldId = new Map<string, PivotDataQueryItem>();
  for (const item of query.items ?? []) {
    const fields = state.sourceFields.filter((field) => (
      axisFieldIds.has(field.id)
      && namesEqual(field.name, item.field, options.locale)
    ));
    if (fields.length === 0) {
      return failure(
        state.pivotTableId,
        "unknownField",
        `PivotTable field "${item.field}" is not displayed on a result axis.`,
        item.field,
      );
    }
    if (fields.length > 1) {
      return failure(
        state.pivotTableId,
        "ambiguousField",
        `PivotTable field "${item.field}" identifies more than one result field.`,
        item.field,
      );
    }

    const fieldId = fields[0]!.id;
    if (itemByFieldId.has(fieldId)) {
      return failure(
        state.pivotTableId,
        "duplicateField",
        `PivotTable field "${item.field}" is specified more than once.`,
        item.field,
      );
    }
    itemByFieldId.set(fieldId, item);
  }

  const members = semanticCells.flatMap((cell) => (
    [...cell.coordinates.row, ...cell.coordinates.column]
  ));
  for (const [fieldId, item] of itemByFieldId) {
    if (!members.some((member) => (
      member.fieldId === fieldId
      && memberMatchesItem(member, item.item, options)
    ))) {
      return failure(
        state.pivotTableId,
        "unknownItem",
        `PivotTable item for field "${item.field}" is not visible in the semantic result.`,
        item.field,
      );
    }
  }

  const matches = new Map<string, PivotResultCell>();
  for (const cell of semanticCells) {
    if (cell.coordinates.measureId !== measure.id) continue;
    const coordinateMembers = [
      ...cell.coordinates.row,
      ...cell.coordinates.column,
    ];
    if (coordinateMembers.length !== itemByFieldId.size) continue;
    if (!coordinateMembers.every((member) => {
      const item = itemByFieldId.get(member.fieldId);
      return item && memberMatchesItem(member, item.item, options);
    })) {
      continue;
    }
    matches.set(createCoordinatesKey(cell.coordinates), cell);
  }

  if (matches.size === 0) {
    return failure(
      state.pivotTableId,
      "missingValue",
      "The requested field and item combination does not identify a PivotTable value.",
    );
  }
  if (matches.size > 1) {
    return failure(
      state.pivotTableId,
      "ambiguousValue",
      "The requested field and item combination identifies more than one PivotTable value.",
    );
  }

  const cell = matches.values().next().value!;
  return {
    ok: true,
    pivotTableId: state.pivotTableId,
    measureId: measure.id,
    coordinates: cloneCoordinates(cell.coordinates),
    value: clonePivotCellValue(cell.value),
  };
}

function memberMatchesItem(
  member: PivotMemberReference,
  item: CellValue,
  options: ResolvePivotDataQueryOptions,
): boolean {
  return valuesEqual(member.value, item, options)
    || valuesEqual(member.displayValue, item, options);
}

function valuesEqual(
  left: CellValue,
  right: CellValue,
  options: ResolvePivotDataQueryOptions,
): boolean {
  if (typeof left === "string" && typeof right === "string") {
    return textValuesEqual(left, right, options.locale);
  }
  return arePivotCellValuesEqual(left, right, options.numericBackend);
}

function textValuesEqual(left: string, right: string, locale?: string): boolean {
  return locale
    ? left.toLocaleLowerCase(locale) === right.toLocaleLowerCase(locale)
    : left.toLocaleLowerCase() === right.toLocaleLowerCase();
}

function namesEqual(left: string, right: string, locale?: string): boolean {
  const normalize = (value: string) => (
    locale
      ? value.trim().toLocaleLowerCase(locale)
      : value.trim().toLocaleLowerCase()
  );
  return normalize(left) === normalize(right);
}

function createCoordinatesKey(coordinates: PivotSemanticCoordinates): string {
  return JSON.stringify([
    coordinates.measureId,
    coordinates.row.map((member) => member.memberId),
    coordinates.column.map((member) => member.memberId),
  ]);
}

function cloneCoordinates(
  coordinates: PivotSemanticCoordinates,
): PivotSemanticCoordinates {
  const cloneMembers = (members: readonly PivotMemberReference[]) => (
    members.map((member) => ({
      ...member,
      value: clonePivotCellValue(member.value),
      displayValue: clonePivotCellValue(member.displayValue),
    }))
  );
  return {
    row: cloneMembers(coordinates.row),
    column: cloneMembers(coordinates.column),
    measureId: coordinates.measureId,
  };
}

function failure(
  pivotTableId: string | undefined,
  code: PivotDataQueryErrorCode,
  message: string,
  field?: string,
): PivotDataQueryResult {
  return {
    ok: false,
    error: {
      code,
      message,
      ...(pivotTableId ? { pivotTableId } : {}),
      ...(field ? { field } : {}),
    },
  };
}
