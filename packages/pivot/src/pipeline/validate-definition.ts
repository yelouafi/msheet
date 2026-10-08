import {getPivotDateGroupingFieldId} from "../date-grouping";
import {getPivotNumericGroupingFieldId} from "../numeric-grouping";
import {getPivotManualGroupingFieldId} from "../manual-grouping";
import {
  isNumericValue,
  type NumericBackend,
} from "@msheet/core/numeric";
import {
  isPivotBaseFieldValueCalculation,
  isPivotGrandTotalMode,
  isPivotReportLayout,
  isPivotValueCalculation,
  isPivotStyleId,
  isPivotSubtotalMode,
  PivotComputationError,
  type PivotAggregation,
  type PivotDefinition,
  type PivotFieldId,
  type PivotLabelFilterOperator,
  type PivotRankFilterDirection,
  type PivotSourceField,
  type PivotValueFilterOperator,
} from "../types";

const SUPPORTED_AGGREGATIONS: ReadonlySet<PivotAggregation> = new Set([
  "sum",
  "count",
  "countNumbers",
  "average",
  "min",
  "max",
]);
const SUPPORTED_LABEL_FILTER_OPERATORS:
ReadonlySet<PivotLabelFilterOperator> = new Set([
  "equals",
  "notEquals",
  "beginsWith",
  "endsWith",
  "contains",
  "doesNotContain",
]);
const SUPPORTED_VALUE_FILTER_OPERATORS:
ReadonlySet<PivotValueFilterOperator> = new Set([
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "between",
  "notBetween",
]);
const SUPPORTED_RANK_FILTER_DIRECTIONS:
ReadonlySet<PivotRankFilterDirection> = new Set([
  "top",
  "bottom",
]);

export function validatePivotDefinition(
  fields: readonly PivotSourceField[],
  definition: PivotDefinition,
  numericBackend: NumericBackend,
): void {
  // Authoring keeps source axes; axis rules may explicitly target an
  // effective grouping level. Computation validates again after grouping.
  const axisReferenceFieldIds = new Set([...definition.rowFieldIds, ...definition.columnFieldIds]);
  for (const id of [...axisReferenceFieldIds]) {
    const date = definition.dateGroupings?.find(rule => rule.fieldId === id);
    if (date) for (const level of date.levels) axisReferenceFieldIds.add(getPivotDateGroupingFieldId(id, level));
    else if (definition.numericGroupings?.some(rule => rule.fieldId === id)) axisReferenceFieldIds.add(getPivotNumericGroupingFieldId(id));
    else if (definition.manualGroupings?.some(rule => rule.fieldId === id)) axisReferenceFieldIds.add(getPivotManualGroupingFieldId(id));
  }
  const collapsedRowMemberIds = definition.collapsedRowMemberIds ?? [];
  if (
    !Array.isArray(collapsedRowMemberIds)
    || collapsedRowMemberIds.some((memberId) => (
      typeof memberId !== "string" || memberId.length === 0
    ))
    || new Set(collapsedRowMemberIds).size !== collapsedRowMemberIds.length
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Collapsed PivotTable row members must have unique non-empty identities.",
    );
  }
  const collapsedColumnMemberIds = definition.collapsedColumnMemberIds ?? [];
  if (
    !Array.isArray(collapsedColumnMemberIds)
    || collapsedColumnMemberIds.some((memberId) => (
      typeof memberId !== "string" || memberId.length === 0
    ))
    || new Set(collapsedColumnMemberIds).size
      !== collapsedColumnMemberIds.length
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Collapsed PivotTable column members must have unique non-empty identities.",
    );
  }

  if (
    definition.grandTotalMode !== undefined
    && !isPivotGrandTotalMode(definition.grandTotalMode)
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot grand-total mode "${String(definition.grandTotalMode)}" is not supported.`,
    );
  }

  if (
    definition.reportLayout !== undefined
    && !isPivotReportLayout(definition.reportLayout)
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      `Pivot report layout "${String(definition.reportLayout)}" is not supported.`,
    );
  }

  if (
    definition.repeatItemLabels !== undefined
    && typeof definition.repeatItemLabels !== "boolean"
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot repeat-item-labels setting must be a boolean.",
    );
  }

  const showItemsWithNoDataFieldIds =
    definition.showItemsWithNoDataFieldIds ?? [];
  if (
    !Array.isArray(showItemsWithNoDataFieldIds)
    || showItemsWithNoDataFieldIds.some((fieldId) => (
      typeof fieldId !== "string" || fieldId.length === 0
    ))
    || new Set(showItemsWithNoDataFieldIds).size
      !== showItemsWithNoDataFieldIds.length
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "Pivot fields showing items with no data must have unique non-empty identities.",
    );
  }

  if (
    definition.style !== undefined
    && (
      !definition.style
      || typeof definition.style !== "object"
      || !isPivotStyleId(definition.style.styleId)
      || typeof definition.style.showRowHeaders !== "boolean"
      || typeof definition.style.showColumnHeaders !== "boolean"
      || typeof definition.style.bandedRows !== "boolean"
      || typeof definition.style.bandedColumns !== "boolean"
    )
  ) {
    throw new PivotComputationError(
      "invalidDefinition",
      "PivotTable style settings are invalid.",
    );
  }

  for (const fieldId of showItemsWithNoDataFieldIds) {
    if (!axisReferenceFieldIds.has(fieldId)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot field "${fieldId}" showing items with no data is not placed on an axis.`,
      );
    }
  }
  const subtotalFieldIds = new Set<string>();
  for (const rule of definition.subtotals ?? []) {
    if (!axisReferenceFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot subtotal field "${rule.fieldId}" is not placed on an axis.`,
      );
    }
    if (subtotalFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot subtotal field "${rule.fieldId}" is duplicated.`,
      );
    }
    if (!isPivotSubtotalMode(rule.mode)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot subtotal mode "${String(rule.mode)}" is not supported.`,
      );
    }
    subtotalFieldIds.add(rule.fieldId);
  }

  const fieldIds = new Set<PivotFieldId>();
  for (const field of fields) {
    if (field.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot source field ids must not be empty.",
      );
    }
    if (fieldIds.has(field.id)) {
      throw new PivotComputationError(
        "duplicateField",
        `Pivot source field id "${field.id}" is duplicated.`,
      );
    }
    fieldIds.add(field.id);
  }

  const axisFieldIds = new Set<PivotFieldId>();
  for (const fieldId of [...definition.rowFieldIds, ...definition.columnFieldIds]) {
    if (!fieldIds.has(fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot axis field "${fieldId}" does not exist in the source schema.`,
      );
    }
    if (axisFieldIds.has(fieldId)) {
      throw new PivotComputationError(
        "duplicateField",
        `Pivot axis field "${fieldId}" is used more than once.`,
      );
    }
    axisFieldIds.add(fieldId);
  }

  const measureIds = new Set<string>();
  const measureCaptions = new Set<string>();
  for (const measure of definition.measures) {
    if (measure.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot measure ids must not be empty.",
      );
    }
    if (measureIds.has(measure.id)) {
      throw new PivotComputationError(
        "duplicateMeasure",
        `Pivot measure id "${measure.id}" is duplicated.`,
      );
    }
    measureIds.add(measure.id);

    const caption = measure.caption.trim();
    if (caption.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot measure captions must not be empty.",
      );
    }
    const captionKey = caption.toLowerCase();
    if (measureCaptions.has(captionKey)) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot measure caption "${measure.caption}" is duplicated.`,
      );
    }
    measureCaptions.add(captionKey);

    if (!fieldIds.has(measure.sourceFieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot measure field "${measure.sourceFieldId}" does not exist in the source schema.`,
      );
    }
    if (!SUPPORTED_AGGREGATIONS.has(measure.summarizeBy)) {
      throw new PivotComputationError(
        "unsupportedAggregation",
        `Pivot aggregation "${measure.summarizeBy}" is not supported.`,
      );
    }
    if (
      measure.valueCalculation !== undefined
      && !isPivotValueCalculation(measure.valueCalculation)
    ) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot value calculation is not supported.",
      );
    }
    if (
      isPivotBaseFieldValueCalculation(measure.valueCalculation)
      && !axisReferenceFieldIds.has(measure.valueCalculation.baseFieldId)
    ) {
      throw new PivotComputationError(
        "invalidDefinition",
        `Pivot base field "${measure.valueCalculation.baseFieldId}" must be placed on a row or column axis.`,
      );
    }
  }

  const filterIds = new Set<string>();
  const axisItemFilterFieldIds = new Set<string>();
  const slicerIds = new Set<string>();
  const labelFilterFieldIds = new Set<string>();
  const valueFilterFieldIds = new Set<string>();
  const rankFilterFieldIds = new Set<string>();
  for (const filter of definition.filters) {
    if (filter.id.length === 0) {
      throw new PivotComputationError(
        "invalidDefinition",
        "Pivot filter ids must not be empty.",
      );
    }
    if (filterIds.has(filter.id)) {
      throw new PivotComputationError(
        "duplicateFilter",
        `Pivot filter id "${filter.id}" is duplicated.`,
      );
    }
    filterIds.add(filter.id);

    if (!fieldIds.has(filter.fieldId) && !(filter.kind !== "items" && filter.kind !== "slicerItems" && axisReferenceFieldIds.has(filter.fieldId))) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot filter field "${filter.fieldId}" does not exist in the source schema.`,
      );
    }
    if (filter.kind === "items" || filter.kind === "slicerItems") {
      if (filter.kind === "slicerItems") {
        if (filter.slicerId.trim().length === 0) {
          throw new PivotComputationError(
            "invalidDefinition",
            `Pivot slicer filter "${filter.id}" must identify its slicer.`,
          );
        }
        if (slicerIds.has(filter.slicerId)) {
          throw new PivotComputationError(
            "duplicateFilter",
            `Pivot slicer "${filter.slicerId}" is used more than once.`,
          );
        }
        slicerIds.add(filter.slicerId);
      }
      if (filter.mode === "include" || filter.mode === "exclude") continue;
      throw new PivotComputationError(
        "unsupportedFilter",
        `Pivot filter "${filter.id}" has an unsupported filter definition.`,
      );
    }
    if (!axisReferenceFieldIds.has(filter.fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot ${filter.kind} filter field "${filter.fieldId}" is not placed on an axis.`,
      );
    }
    if (filter.kind === "axisItems") {
      if (axisItemFilterFieldIds.has(filter.fieldId)) {
        throw new PivotComputationError(
          "duplicateFilter",
          `Pivot axis item filter field "${filter.fieldId}" is used more than once.`,
        );
      }
      axisItemFilterFieldIds.add(filter.fieldId);
      if (filter.mode === "include" || filter.mode === "exclude") continue;
      throw new PivotComputationError(
        "unsupportedFilter",
        `Pivot filter "${filter.id}" has an unsupported filter definition.`,
      );
    }
    if (filter.kind === "label") {
      if (labelFilterFieldIds.has(filter.fieldId)) {
        throw new PivotComputationError(
          "duplicateFilter",
          `Pivot label filter field "${filter.fieldId}" is used more than once.`,
        );
      }
      labelFilterFieldIds.add(filter.fieldId);
      if (
        !SUPPORTED_LABEL_FILTER_OPERATORS.has(filter.operator)
        || typeof filter.value !== "string"
        || filter.value.trim().length === 0
      ) {
        throw new PivotComputationError(
          "unsupportedFilter",
          `Pivot filter "${filter.id}" has an unsupported filter definition.`,
        );
      }
      continue;
    }

    if (filter.kind === "rank") {
      if (rankFilterFieldIds.has(filter.fieldId)) {
        throw new PivotComputationError(
          "duplicateFilter",
          `Pivot rank filter field "${filter.fieldId}" is used more than once.`,
        );
      }
      rankFilterFieldIds.add(filter.fieldId);
      if (
        !SUPPORTED_RANK_FILTER_DIRECTIONS.has(filter.direction)
        || !measureIds.has(filter.measureId)
        || !Number.isSafeInteger(filter.count)
        || filter.count < 1
      ) {
        throw new PivotComputationError(
          !measureIds.has(filter.measureId)
            ? "unknownMeasure"
            : "unsupportedFilter",
          `Pivot filter "${filter.id}" has an unsupported filter definition.`,
        );
      }
      continue;
    }

    if (valueFilterFieldIds.has(filter.fieldId)) {
      throw new PivotComputationError(
        "duplicateFilter",
        `Pivot value filter field "${filter.fieldId}" is used more than once.`,
      );
    }
    valueFilterFieldIds.add(filter.fieldId);
    const requiresSecondValue = filter.operator === "between"
      || filter.operator === "notBetween";
    if (
      !SUPPORTED_VALUE_FILTER_OPERATORS.has(filter.operator)
      || !measureIds.has(filter.measureId)
      || !isNumericValue(filter.value)
      || (
        requiresSecondValue
          ? (
              !isNumericValue(filter.secondValue)
              || numericBackend.compare(
                filter.value,
                filter.secondValue,
              ) > 0
            )
          : filter.secondValue !== undefined
      )
    ) {
      throw new PivotComputationError(
        !measureIds.has(filter.measureId)
          ? "unknownMeasure"
          : "unsupportedFilter",
        `Pivot filter "${filter.id}" has an unsupported filter definition.`,
      );
    }
  }

  const sortFieldIds = new Set<string>();
  for (const rule of definition.sort ?? []) {
    if (sortFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "duplicateSort",
        `Pivot sort field "${rule.fieldId}" is used more than once.`,
      );
    }
    sortFieldIds.add(rule.fieldId);

    if (!axisReferenceFieldIds.has(rule.fieldId)) {
      throw new PivotComputationError(
        "unknownField",
        `Pivot sort field "${rule.fieldId}" is not placed on an axis.`,
      );
    }
    if (
      rule.direction !== "ascending"
      && rule.direction !== "descending"
    ) {
      throw new PivotComputationError(
        "unsupportedSort",
        `Pivot sort field "${rule.fieldId}" has an unsupported direction.`,
      );
    }
    if (rule.by.kind === "label") continue;
    if (rule.by.kind !== "value") {
      throw new PivotComputationError(
        "unsupportedSort",
        `Pivot sort field "${rule.fieldId}" has an unsupported sort definition.`,
      );
    }
    if (!measureIds.has(rule.by.measureId)) {
      throw new PivotComputationError(
        "unknownMeasure",
        `Pivot sort measure "${rule.by.measureId}" does not exist.`,
      );
    }
  }
}
