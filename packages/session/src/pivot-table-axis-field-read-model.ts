import type { NumericBackend } from "@msheet/core/numeric";
import type {
  PivotDefinition,
  PivotLabelFilter,
  PivotRankFilter,
  PivotSortRule,
  PivotValueFilter,
} from "@msheet/core/pivot-definition";
import type {
  SpreadsheetPivotTable,
} from "@msheet/workbook";
import type {
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableLabelFilterReadModel,
  SpreadsheetPivotTableRankFilterReadModel,
  SpreadsheetPivotTableSortCommandOption,
  SpreadsheetPivotTableValueFilterReadModel,
} from "./pivot-table-session";
import type {
  SpreadsheetPivotTableAxisItemFilterReadModel,
} from "./pivot-table-filter-read-model";

export interface SpreadsheetPivotTableAxisFieldReadModel {
  clearFiltersCommand: Extract<
    SpreadsheetPivotTableFieldCommand,
    { kind: "clearPivotTableFieldFilters" }
  >;
  isFiltered: boolean;
  itemFilter?: SpreadsheetPivotTableAxisItemFilterReadModel;
  labelFilter: SpreadsheetPivotTableLabelFilterReadModel;
  rankFilter: SpreadsheetPivotTableRankFilterReadModel;
  sortOptionId: string;
  sortOptions: readonly SpreadsheetPivotTableSortCommandOption[];
  valueFilter: SpreadsheetPivotTableValueFilterReadModel;
}

export function createPivotTableAxisFieldReadModel(
  pivotTable: SpreadsheetPivotTable,
  definition: PivotDefinition,
  fieldId: string,
  numericBackend: NumericBackend,
  itemFilter?: SpreadsheetPivotTableAxisItemFilterReadModel,
): SpreadsheetPivotTableAxisFieldReadModel {
  const currentRule = (definition.sort ?? []).find(
    (rule) => rule.fieldId === fieldId,
  );
  const sortOptions: SpreadsheetPivotTableSortCommandOption[] = [{
    id: "none",
    kind: "none",
    command: {
      kind: "clearPivotTableFieldSort",
      pivotTableId: pivotTable.id,
      fieldId,
    },
  }];

  for (const direction of ["ascending", "descending"] as const) {
    sortOptions.push({
      id: `label:${direction}`,
      kind: "label",
      direction,
      command: {
        kind: "setPivotTableFieldSort",
        pivotTableId: pivotTable.id,
        fieldId,
        direction,
        by: { kind: "label" },
      },
    });
  }
  for (const measure of definition.measures) {
    for (const direction of ["descending", "ascending"] as const) {
      sortOptions.push({
        id: `value:${measure.id}:${direction}`,
        kind: "value",
        direction,
        measureCaption: measure.caption,
        measureId: measure.id,
        command: {
          kind: "setPivotTableFieldSort",
          pivotTableId: pivotTable.id,
          fieldId,
          direction,
          by: {
            kind: "value",
            measureId: measure.id,
          },
        },
      });
    }
  }

  const filter = definition.filters.find((candidate) => (
    candidate.kind === "label" && candidate.fieldId === fieldId
  )) as PivotLabelFilter | undefined;
  const operator = filter?.operator ?? "contains";
  const value = filter?.value ?? "";
  const valueFilter = definition.filters.find((candidate) => (
    candidate.kind === "value" && candidate.fieldId === fieldId
  )) as PivotValueFilter | undefined;
  const valueFilterOperator = valueFilter?.operator ?? "greaterThan";
  const valueFilterMeasureId =
    valueFilter?.measureId ?? definition.measures[0]?.id ?? "";
  const valueFilterValue = valueFilter
    ? numericBackend.toCanonicalString(valueFilter.value)
    : "";
  const valueFilterSecondValue = valueFilter?.secondValue
    ? numericBackend.toCanonicalString(valueFilter.secondValue)
    : "";
  const rankFilter = definition.filters.find((candidate) => (
    candidate.kind === "rank" && candidate.fieldId === fieldId
  )) as PivotRankFilter | undefined;
  const rankFilterMeasureId =
    rankFilter?.measureId ?? definition.measures[0]?.id ?? "";
  const rankFilterDirection = rankFilter?.direction ?? "top";
  const rankFilterCount = rankFilter?.count ?? 10;

  return {
    clearFiltersCommand: {
      kind: "clearPivotTableFieldFilters",
      pivotTableId: pivotTable.id,
      fieldId,
    },
    isFiltered: Boolean(filter || valueFilter || rankFilter),
    ...(itemFilter ? {
      itemFilter,
      isFiltered: Boolean(
        itemFilter.isActive || filter || valueFilter || rankFilter,
      ),
    } : {}),
    labelFilter: {
      isActive: Boolean(filter),
      operator,
      value,
      applyCommand: {
        kind: "setPivotTableFieldLabelFilter",
        pivotTableId: pivotTable.id,
        fieldId,
        operator,
        value,
      },
      clearCommand: {
        kind: "clearPivotTableFieldLabelFilter",
        pivotTableId: pivotTable.id,
        fieldId,
      },
    },
    rankFilter: {
      isActive: Boolean(rankFilter),
      measureId: rankFilterMeasureId,
      measures: definition.measures.map((measure) => ({
        id: measure.id,
        label: measure.caption,
      })),
      direction: rankFilterDirection,
      count: rankFilterCount,
      applyCommand: {
        kind: "setPivotTableFieldRankFilter",
        pivotTableId: pivotTable.id,
        fieldId,
        measureId: rankFilterMeasureId,
        direction: rankFilterDirection,
        count: String(rankFilterCount),
      },
      clearCommand: {
        kind: "clearPivotTableFieldRankFilter",
        pivotTableId: pivotTable.id,
        fieldId,
      },
    },
    valueFilter: {
      isActive: Boolean(valueFilter),
      measureId: valueFilterMeasureId,
      measures: definition.measures.map((measure) => ({
        id: measure.id,
        label: measure.caption,
      })),
      operator: valueFilterOperator,
      value: valueFilterValue,
      secondValue: valueFilterSecondValue,
      applyCommand: {
        kind: "setPivotTableFieldValueFilter",
        pivotTableId: pivotTable.id,
        fieldId,
        measureId: valueFilterMeasureId,
        operator: valueFilterOperator,
        value: valueFilterValue,
        ...(valueFilterOperator === "between"
          || valueFilterOperator === "notBetween"
          ? { secondValue: valueFilterSecondValue }
          : {}),
      },
      clearCommand: {
        kind: "clearPivotTableFieldValueFilter",
        pivotTableId: pivotTable.id,
        fieldId,
      },
    },
    sortOptionId: currentRule
      ? getPivotSortOptionId(currentRule)
      : "none",
    sortOptions,
  };
}

function getPivotSortOptionId(rule: PivotSortRule): string {
  return rule.by.kind === "label"
    ? `label:${rule.direction}`
    : `value:${rule.by.measureId}:${rule.direction}`;
}
