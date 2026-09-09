import type { NumericBackend } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import type { PivotResult } from "./types";
import type { ResolvedPivotSourceField } from "./source";
import type { PivotSemanticLookupIndex } from "./semantic-index";
import { createPivotSemanticLookupIndex } from "./semantic-index";
import type { PivotSemanticCoordinates } from "./types";

export interface PivotDataQueryState {
  readonly pivotTableId: string;
  readonly result: PivotResult | null;
  readonly sourceFields: readonly ResolvedPivotSourceField[] | null;
  readonly semanticIndex?: PivotSemanticLookupIndex | null;
}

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
  state: PivotDataQueryState,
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

  const semanticIndex = state.semanticIndex?.supports(
    options.locale,
    options.numericBackend,
  )
    ? state.semanticIndex
    : createPivotSemanticLookupIndex(result, state.sourceFields, options);
  const captionMeasureIds = semanticIndex.findMeasureIdsByCaption(
    query.dataField,
  );
  const measureIds = captionMeasureIds.length > 0
    ? captionMeasureIds
    : semanticIndex.findMeasureIdsBySourceFieldName(query.dataField);
  if (measureIds.length === 0) {
    return failure(
      state.pivotTableId,
      "unknownDataField",
      `PivotTable data field "${query.dataField}" does not exist.`,
    );
  }
  if (measureIds.length > 1) {
    return failure(
      state.pivotTableId,
      "ambiguousDataField",
      `PivotTable data field "${query.dataField}" identifies more than one value field.`,
    );
  }

  const measureId = measureIds[0]!;
  const itemByFieldId = new Map<string, PivotDataQueryItem>();
  for (const item of query.items ?? []) {
    const fieldIds = semanticIndex.findAxisFieldIdsByName(item.field);
    if (fieldIds.length === 0) {
      return failure(
        state.pivotTableId,
        "unknownField",
        `PivotTable field "${item.field}" is not displayed on a result axis.`,
        item.field,
      );
    }
    if (fieldIds.length > 1) {
      return failure(
        state.pivotTableId,
        "ambiguousField",
        `PivotTable field "${item.field}" identifies more than one result field.`,
        item.field,
      );
    }

    const fieldId = fieldIds[0]!;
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

  for (const [fieldId, item] of itemByFieldId) {
    if (!semanticIndex.hasItem(fieldId, item.item)) {
      return failure(
        state.pivotTableId,
        "unknownItem",
        `PivotTable item for field "${item.field}" is not visible in the semantic result.`,
        item.field,
      );
    }
  }

  const matches = semanticIndex.findCells(
    measureId,
    [...itemByFieldId].map(([fieldId, item]) => ({
      fieldId,
      item: item.item,
    })),
  );

  if (matches.length === 0) {
    return failure(
      state.pivotTableId,
      "missingValue",
      "The requested field and item combination does not identify a PivotTable value.",
    );
  }
  if (matches.length > 1) {
    return failure(
      state.pivotTableId,
      "ambiguousValue",
      "The requested field and item combination identifies more than one PivotTable value.",
    );
  }

  const cell = matches[0]!;
  return {
    ok: true,
    pivotTableId: state.pivotTableId,
    measureId,
    coordinates: cell.coordinates,
    value: cell.value,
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
