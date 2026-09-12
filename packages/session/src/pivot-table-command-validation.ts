import { isNumericValue } from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";
import {
  isPivotGrandTotalMode,
  isPivotReportLayout,
  isPivotStyleId,
  isPivotSubtotalMode,
  isPivotValueCalculation,
  isSupportedPivotDateGroupingLevels,
} from "@msheet/pivot";
import type {
  PivotAggregation,
  PivotLabelFilterOperator,
  PivotRankFilterDirection,
  PivotSortBy,
  PivotSortDirection,
  PivotValueFilterOperator,
} from "@msheet/core/pivot-definition";
import type {
  SpreadsheetCreatePivotTableCommand,
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableFieldArea,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableStyleOptionId,
} from "./pivot-table-session";
import {
  isPivotTableDestinationInput,
  isPivotTableRangeSourceInput,
} from "./pivot-table-source-lifecycle";

const PIVOT_FIELD_AREAS: readonly SpreadsheetPivotTableFieldArea[] = [
  "filters",
  "columns",
  "rows",
  "values",
];
const PIVOT_AGGREGATIONS: readonly PivotAggregation[] = [
  "sum",
  "count",
  "countNumbers",
  "average",
  "min",
  "max",
];

export function isSpreadsheetCreatePivotTableCommand(
  command: unknown,
): command is SpreadsheetCreatePivotTableCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  return candidate.kind === "createPivotTableFromSelection"
    && isPivotTableDestinationInput(candidate.destination, true)
    && (
      candidate.initialFieldPlacement === undefined
      || candidate.initialFieldPlacement === "empty"
      || candidate.initialFieldPlacement === "automatic"
    );
}

export function isSpreadsheetPivotTableCommand(
  command: unknown,
): command is SpreadsheetPivotTableCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  return typeof candidate.pivotTableId === "string"
    && candidate.pivotTableId.length > 0
    && (
      (
        candidate.kind === "selectPivotTableRegion"
        && (
          candidate.target === "report"
          || candidate.target === "labels"
          || candidate.target === "values"
        )
      )
      || (
        candidate.kind === "showPivotTableDetails"
        && typeof candidate.sheetId === "string"
        && candidate.sheetId.length > 0
        && Number.isInteger(candidate.row)
        && (candidate.row as number) >= 0
        && Number.isInteger(candidate.col)
        && (candidate.col as number) >= 0
      )
      || candidate.kind === "refreshPivotTable"
      || candidate.kind === "refreshAllPivotTables"
      || (
        candidate.kind === "setPivotSourceRefreshPolicy"
        && (candidate.policy === "manual" || candidate.policy === "onSourceChange")
      )
      || candidate.kind === "deletePivotTable"
      || (
        candidate.kind === "movePivotTable"
        && isPivotTableDestinationInput(candidate.destination, false)
      )
      || (
        candidate.kind === "duplicatePivotTable"
        && isPivotTableDestinationInput(candidate.destination, false)
      )
      || (
        candidate.kind === "changePivotTableSource"
        && isPivotTableRangeSourceInput(candidate.source)
      )
      || (
        candidate.kind === "setPivotTableGrandTotalMode"
        && isPivotGrandTotalMode(candidate.mode)
      )
      || (
        candidate.kind === "setPivotTableReportLayout"
        && isPivotReportLayout(candidate.layout)
      )
      || (
        candidate.kind === "setPivotTableRepeatItemLabels"
        && typeof candidate.repeat === "boolean"
      )
      || (
        candidate.kind === "setPivotTableStyle"
        && isPivotStyleId(candidate.styleId)
      )
      || (
        candidate.kind === "setPivotTableStyleOption"
        && isPivotTableStyleOptionId(candidate.option)
        && typeof candidate.value === "boolean"
      )
      || (
        (
          candidate.kind === "setPivotTableRowMemberExpanded"
          || candidate.kind === "setPivotTableColumnMemberExpanded"
        )
        && typeof candidate.memberId === "string"
        && candidate.memberId.length > 0
        && typeof candidate.expanded === "boolean"
      )
      || (
        candidate.kind === "groupPivotTableItems"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && typeof candidate.groupId === "string"
        && candidate.groupId.length > 0
        && typeof candidate.name === "string"
        && Array.isArray(candidate.items)
        && candidate.items.every(isPivotCommandCellValue)
      )
      || (
        candidate.kind === "ungroupPivotTableItems"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && Array.isArray(candidate.groupIds)
        && candidate.groupIds.length > 0
        && candidate.groupIds.every((groupId) => (
          typeof groupId === "string" && groupId.length > 0
        ))
      )
      || (
        candidate.kind === "configurePivotTableManualGrouping"
        && typeof candidate.fieldId === "string"
        && candidate.fieldId.length > 0
        && typeof candidate.fieldName === "string"
        && Array.isArray(candidate.groups)
        && candidate.groups.length > 0
        && candidate.groups.every((group) => (
          typeof group === "object"
          && group !== null
          && "id" in group
          && typeof group.id === "string"
          && group.id.length > 0
          && "name" in group
          && typeof group.name === "string"
        ))
      )
    );
}

export function isSpreadsheetPivotTableFieldCommand(
  command: unknown,
): command is SpreadsheetPivotTableFieldCommand {
  if (!command || typeof command !== "object") return false;
  const candidate = command as Record<string, unknown>;
  if (
    typeof candidate.pivotTableId !== "string"
    || candidate.pivotTableId.length === 0
    || typeof candidate.kind !== "string"
  ) {
    return false;
  }

  switch (candidate.kind) {
    case "addPivotTableField":
      return typeof candidate.fieldId === "string"
        && isPivotTableFieldArea(candidate.area)
        && isOptionalPivotTableTargetIndex(candidate.toIndex);
    case "movePivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.fromArea)
        && isPivotTableFieldArea(candidate.toArea)
        && isOptionalPivotTableTargetIndex(candidate.toIndex);
    case "removePivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.area);
    case "reorderPivotTableField":
      return typeof candidate.itemId === "string"
        && isPivotTableFieldArea(candidate.area)
        && typeof candidate.toIndex === "number"
        && Number.isInteger(candidate.toIndex)
        && candidate.toIndex >= 0;
    case "setPivotTableMeasureAggregation":
      return typeof candidate.measureId === "string"
        && isPivotAggregation(candidate.aggregation);
    case "setPivotTableMeasureCaption":
      return typeof candidate.measureId === "string"
        && typeof candidate.caption === "string";
    case "setPivotTableMeasureSettings":
      return typeof candidate.measureId === "string"
        && typeof candidate.caption === "string"
        && isPivotValueCalculation(candidate.valueCalculation)
        && (
          candidate.displayFormat === undefined
          || typeof candidate.displayFormat === "string"
        );
    case "setPivotTableFilterSelection":
      return typeof candidate.filterId === "string"
        && Array.isArray(candidate.selectedMemberKeys)
        && candidate.selectedMemberKeys.every((key) => typeof key === "string");
    case "clearPivotTableFilter":
      return typeof candidate.filterId === "string";
    case "setPivotTableFieldItemFilterSelection":
      return typeof candidate.fieldId === "string"
        && Array.isArray(candidate.selectedMemberKeys)
        && candidate.selectedMemberKeys.every((key) => typeof key === "string");
    case "clearPivotTableFieldItemFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldLabelFilter":
      return typeof candidate.fieldId === "string"
        && isPivotLabelFilterOperator(candidate.operator)
        && typeof candidate.value === "string";
    case "clearPivotTableFieldLabelFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldValueFilter":
      return typeof candidate.fieldId === "string"
        && typeof candidate.measureId === "string"
        && isPivotValueFilterOperator(candidate.operator)
        && typeof candidate.value === "string"
        && (
          candidate.secondValue === undefined
          || typeof candidate.secondValue === "string"
        );
    case "clearPivotTableFieldValueFilter":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldRankFilter":
      return typeof candidate.fieldId === "string"
        && typeof candidate.measureId === "string"
        && isPivotRankFilterDirection(candidate.direction)
        && typeof candidate.count === "string";
    case "clearPivotTableFieldRankFilter":
    case "clearPivotTableFieldFilters":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldSubtotal":
      return typeof candidate.fieldId === "string"
        && isPivotSubtotalMode(candidate.mode);
    case "setPivotTableFieldShowItemsWithNoData":
      return typeof candidate.fieldId === "string"
        && typeof candidate.value === "boolean";
    case "setPivotTableFieldDateGrouping":
      return typeof candidate.fieldId === "string"
        && Array.isArray(candidate.levels)
        && (
          candidate.levels.length === 0
          || isSupportedPivotDateGroupingLevels(candidate.levels)
        );
    case "setPivotTableFieldNumericGrouping":
      return typeof candidate.fieldId === "string"
        && typeof candidate.start === "string"
        && typeof candidate.end === "string"
        && typeof candidate.step === "string";
    case "clearPivotTableFieldNumericGrouping":
      return typeof candidate.fieldId === "string";
    case "setPivotTableFieldSort":
      return typeof candidate.fieldId === "string"
        && isPivotSortDirection(candidate.direction)
        && isPivotSortBy(candidate.by);
    case "clearPivotTableFieldSort":
      return typeof candidate.fieldId === "string";
    default:
      return false;
  }
}

function isPivotCommandCellValue(value: unknown): value is CellValue {
  if (
    value === null
    || typeof value === "string"
    || typeof value === "boolean"
    || isNumericValue(value)
  ) {
    return true;
  }
  return typeof value === "object"
    && value !== null
    && "type" in value
    && typeof value.type === "string";
}

function isPivotTableStyleOptionId(
  value: unknown,
): value is SpreadsheetPivotTableStyleOptionId {
  return value === "showRowHeaders"
    || value === "showColumnHeaders"
    || value === "bandedRows"
    || value === "bandedColumns";
}

function isPivotTableFieldArea(
  value: unknown,
): value is SpreadsheetPivotTableFieldArea {
  return typeof value === "string"
    && PIVOT_FIELD_AREAS.includes(value as SpreadsheetPivotTableFieldArea);
}

function isPivotAggregation(value: unknown): value is PivotAggregation {
  return typeof value === "string"
    && PIVOT_AGGREGATIONS.includes(value as PivotAggregation);
}

function isPivotSortDirection(value: unknown): value is PivotSortDirection {
  return value === "ascending" || value === "descending";
}

function isPivotSortBy(value: unknown): value is PivotSortBy {
  if (!value || typeof value !== "object") return false;
  const candidate = value as Record<string, unknown>;
  return candidate.kind === "label"
    || (
      candidate.kind === "value"
      && typeof candidate.measureId === "string"
      && candidate.measureId.length > 0
    );
}

export function isPivotLabelFilterOperator(
  value: unknown,
): value is PivotLabelFilterOperator {
  return value === "equals"
    || value === "notEquals"
    || value === "beginsWith"
    || value === "endsWith"
    || value === "contains"
    || value === "doesNotContain";
}

export function isPivotValueFilterOperator(
  value: unknown,
): value is PivotValueFilterOperator {
  return value === "equals"
    || value === "notEquals"
    || value === "greaterThan"
    || value === "greaterThanOrEqual"
    || value === "lessThan"
    || value === "lessThanOrEqual"
    || value === "between"
    || value === "notBetween";
}

export function isPivotRankFilterDirection(
  value: unknown,
): value is PivotRankFilterDirection {
  return value === "top" || value === "bottom";
}

function isOptionalPivotTableTargetIndex(value: unknown): boolean {
  return value === undefined
    || (
      typeof value === "number"
      && Number.isInteger(value)
      && value >= 0
    );
}
