import {
  DEFAULT_PIVOT_GRAND_TOTAL_MODE,
  DEFAULT_PIVOT_REPORT_LAYOUT,
  DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
  isPivotBaseItemValueCalculation,
  isPivotGrandTotalMode,
  isPivotReportLayout,
  normalizePivotStyleOptions,
  type NormalizedPivotDefinition,
  type PivotDefinition,
  type PivotFilter,
  type PivotMeasure,
} from "./types";
import { clonePivotCellValue } from "./value";

export const PIVOT_DEFINITION_SCHEMA_VERSION = 6 as const;

/**
 * Current durable PivotTable definition shape.
 *
 * The version belongs to the persisted boundary only. Runtime definitions are
 * represented by `NormalizedPivotDefinition` and do not carry persistence
 * metadata.
 */
export interface PersistedPivotDefinitionV6
  extends NormalizedPivotDefinition {
  schemaVersion: typeof PIVOT_DEFINITION_SCHEMA_VERSION;
}

export type PersistedPivotDefinition = PersistedPivotDefinitionV6;

function clonePivotFilter(filter: PivotFilter): PivotFilter {
  if (
    filter.kind === "items"
    || filter.kind === "axisItems"
    || filter.kind === "slicerItems"
  ) {
    return {
      ...filter,
      items: filter.items.map(clonePivotCellValue),
    };
  }
  if (filter.kind === "value") {
    return {
      ...filter,
      value: { ...filter.value },
      ...(filter.secondValue
        ? { secondValue: { ...filter.secondValue } }
        : {}),
    };
  }
  return { ...filter };
}

export function clonePivotMeasure(measure: PivotMeasure): PivotMeasure {
  const valueCalculation = measure.valueCalculation;
  return {
    ...measure,
    ...(valueCalculation
      ? {
          valueCalculation: isPivotBaseItemValueCalculation(valueCalculation)
            ? {
                ...valueCalculation,
                baseItem: valueCalculation.baseItem.kind === "item"
                  ? {
                      kind: "item" as const,
                      value: clonePivotCellValue(
                        valueCalculation.baseItem.value,
                      ),
                    }
                  : { ...valueCalculation.baseItem },
              }
            : { ...valueCalculation },
        }
      : {}),
  };
}

/**
 * Converts sparse authoring inputs into the one complete shape used by
 * workbook runtime state.
 */
export function normalizePivotDefinition(
  definition: PivotDefinition,
): NormalizedPivotDefinition {
  return {
    rowFieldIds: [...definition.rowFieldIds],
    columnFieldIds: [...definition.columnFieldIds],
    filters: definition.filters.map(clonePivotFilter),
    measures: definition.measures.map(clonePivotMeasure),
    collapsedRowMemberIds: [...(definition.collapsedRowMemberIds ?? [])],
    collapsedColumnMemberIds: [...(definition.collapsedColumnMemberIds ?? [])],
    grandTotalMode: isPivotGrandTotalMode(definition.grandTotalMode)
      ? definition.grandTotalMode
      : DEFAULT_PIVOT_GRAND_TOTAL_MODE,
    subtotals: (definition.subtotals ?? []).map((rule) => ({ ...rule })),
    reportLayout: isPivotReportLayout(definition.reportLayout)
      ? definition.reportLayout
      : DEFAULT_PIVOT_REPORT_LAYOUT,
    repeatItemLabels: typeof definition.repeatItemLabels === "boolean"
      ? definition.repeatItemLabels
      : DEFAULT_PIVOT_REPEAT_ITEM_LABELS,
    dateGroupings: (definition.dateGroupings ?? []).map((rule) => ({
      fieldId: rule.fieldId,
      levels: [...rule.levels],
    })),
    numericGroupings: (definition.numericGroupings ?? []).map((rule) => ({
      fieldId: rule.fieldId,
      start: { ...rule.start },
      end: { ...rule.end },
      step: { ...rule.step },
    })),
    manualGroupings: (definition.manualGroupings ?? []).map((rule) => ({
      fieldId: rule.fieldId,
      fieldName: rule.fieldName,
      groups: rule.groups.map((group) => ({
        id: group.id,
        name: group.name,
        items: group.items.map(clonePivotCellValue),
      })),
    })),
    showItemsWithNoDataFieldIds: [
      ...(definition.showItemsWithNoDataFieldIds ?? []),
    ],
    sort: (definition.sort ?? []).map((rule) => ({
      ...rule,
      by: { ...rule.by },
    })),
    style: normalizePivotStyleOptions(definition.style),
  };
}

export function createPersistedPivotDefinition(
  definition: PivotDefinition | NormalizedPivotDefinition,
): PersistedPivotDefinition {
  return {
    schemaVersion: PIVOT_DEFINITION_SCHEMA_VERSION,
    ...normalizePivotDefinition(definition),
  };
}
