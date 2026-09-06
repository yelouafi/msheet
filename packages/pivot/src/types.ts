import type {
  PivotBaseFieldValueCalculation,
  PivotBaseItemValueCalculation,
  PivotDateGroupingLevel,
  PivotDefinition,
  PivotFieldId,
  PivotGrandTotalMode,
  PivotPercentageValueCalculationKind,
  PivotReportLayout,
  PivotStyleId,
  PivotStyleOptions,
  PivotSubtotalMode,
  PivotValueCalculation,
} from "@msheet/core/pivot-definition";
export type {
  NormalizedPivotDefinition,
  PivotAggregation,
  PivotAxisItemFilter,
  PivotBaseFieldValueCalculation,
  PivotBaseItemValueCalculation,
  PivotDateGroupingLevel,
  PivotDateGroupingRule,
  PivotDefinition,
  PivotFieldId,
  PivotFilter,
  PivotFilterId,
  PivotGrandTotalMode,
  PivotItemFilter,
  PivotItemFilterMode,
  PivotLabelFilter,
  PivotLabelFilterOperator,
  PivotManualGroup,
  PivotManualGroupingRule,
  PivotMeasure,
  PivotMeasureId,
  PivotMemberId,
  PivotMemberNode,
  PivotMemberReference,
  PivotNumericGroupingRule,
  PivotPercentageValueCalculationKind,
  PivotRankFilter,
  PivotRankFilterDirection,
  PivotReportLayout,
  PivotResult,
  PivotResultCell,
  PivotResultValueRole,
  PivotSemanticCoordinates,
  PivotSlicerItemFilter,
  PivotSortBy,
  PivotSortDirection,
  PivotSortRule,
  PivotStyleId,
  PivotStyleOptions,
  PivotSubtotalMode,
  PivotSubtotalRule,
  PivotValueCalculation,
  PivotValueCalculationBaseItem,
  PivotValueFilter,
  PivotValueFilterOperator,
} from "@msheet/core/pivot-definition";
import type {
  NumericBackend,
  NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export type PivotSourceFieldKind =
  | "blank"
  | "boolean"
  | "date"
  | "date-time"
  | "mixed"
  | "number"
  | "text"
  | "time";

export interface PivotSourceField {
  id: PivotFieldId;
  name: string;
  kind?: PivotSourceFieldKind;
  /** Source-cell display format used when rendering semantic member labels. */
  displayFormat?: string;
  dateGrouping?: {
    sourceFieldId: PivotFieldId;
    level: PivotDateGroupingLevel;
    memberLabels?: readonly string[];
  };
  numericGrouping?: {
    sourceFieldId: PivotFieldId;
    start: NumericValue;
    end: NumericValue;
    step: NumericValue;
  };
  manualGrouping?: {
    sourceFieldId: PivotFieldId;
    groups: readonly {
      id: string;
      name: string;
    }[];
  };
}

export interface PivotRecord {
  readonly [fieldId: PivotFieldId]: CellValue | undefined;
}

export type PivotBaseItemValueCalculationKind =
  | "differenceFrom"
  | "percentDifferenceFrom";

export type PivotBaseFieldValueCalculationKind =
  | PivotBaseItemValueCalculationKind
  | "runningTotal"
  | "percentRunningTotal"
  | "rankSmallestToLargest"
  | "rankLargestToSmallest";

export type PivotValueCalculationKind =
  | "normal"
  | PivotPercentageValueCalculationKind
  | PivotBaseFieldValueCalculationKind;

export const DEFAULT_PIVOT_VALUE_CALCULATION: PivotValueCalculation = {
  kind: "normal",
};
export const DEFAULT_PIVOT_PERCENT_DISPLAY_FORMAT = "0.00%";

export function isPivotValueCalculation(
  value: unknown,
): value is PivotValueCalculation {
  if (typeof value !== "object" || value === null || !("kind" in value)) {
    return false;
  }
  const calculation = value as Partial<PivotValueCalculation>;
  if (
    calculation.kind === "normal"
    || calculation.kind === "percentOfGrandTotal"
    || calculation.kind === "percentOfRowTotal"
    || calculation.kind === "percentOfColumnTotal"
    || calculation.kind === "percentOfParentRowTotal"
    || calculation.kind === "percentOfParentColumnTotal"
  ) {
    return true;
  }
  if (
    (
      calculation.kind === "runningTotal"
      || calculation.kind === "percentRunningTotal"
      || calculation.kind === "rankSmallestToLargest"
      || calculation.kind === "rankLargestToSmallest"
    )
    && "baseFieldId" in calculation
    && typeof calculation.baseFieldId === "string"
    && calculation.baseFieldId.length > 0
  ) {
    return true;
  }
  if (
    (
      calculation.kind !== "differenceFrom"
      && calculation.kind !== "percentDifferenceFrom"
    )
    || !("baseFieldId" in calculation)
    || typeof calculation.baseFieldId !== "string"
    || calculation.baseFieldId.length === 0
    || !("baseItem" in calculation)
    || typeof calculation.baseItem !== "object"
    || calculation.baseItem === null
    || !("kind" in calculation.baseItem)
  ) {
    return false;
  }
  const baseItem = calculation.baseItem;
  return baseItem.kind === "previous"
    || baseItem.kind === "next"
    || (
      baseItem.kind === "item"
      && "value" in baseItem
      && baseItem.value !== undefined
    );
}

export function isPivotPercentageValueCalculation(
  value: PivotValueCalculation | undefined,
): value is PivotValueCalculation & {
  kind: PivotPercentageValueCalculationKind;
} {
  return value?.kind === "percentOfGrandTotal"
    || value?.kind === "percentOfRowTotal"
    || value?.kind === "percentOfColumnTotal"
    || value?.kind === "percentOfParentRowTotal"
    || value?.kind === "percentOfParentColumnTotal"
    || value?.kind === "percentDifferenceFrom"
    || value?.kind === "percentRunningTotal";
}

export function isPivotBaseItemValueCalculation(
  value: PivotValueCalculation | undefined,
): value is PivotBaseItemValueCalculation {
  return value?.kind === "differenceFrom"
    || value?.kind === "percentDifferenceFrom";
}

export function isPivotBaseFieldValueCalculation(
  value: PivotValueCalculation | undefined,
): value is PivotBaseFieldValueCalculation {
  return isPivotBaseItemValueCalculation(value)
    || value?.kind === "runningTotal"
    || value?.kind === "percentRunningTotal"
    || value?.kind === "rankSmallestToLargest"
    || value?.kind === "rankLargestToSmallest";
}

export const DEFAULT_PIVOT_GRAND_TOTAL_MODE: PivotGrandTotalMode =
  "rowsAndColumns";

export function isPivotGrandTotalMode(
  value: unknown,
): value is PivotGrandTotalMode {
  return value === "rowsAndColumns"
    || value === "rowsOnly"
    || value === "columnsOnly"
    || value === "off";
}

export function isPivotSubtotalMode(
  value: unknown,
): value is PivotSubtotalMode {
  return value === "none" || value === "automatic";
}

export const DEFAULT_PIVOT_REPORT_LAYOUT: PivotReportLayout = "tabular";
export const DEFAULT_PIVOT_REPEAT_ITEM_LABELS = true;

export function isPivotReportLayout(
  value: unknown,
): value is PivotReportLayout {
  return value === "compact" || value === "outline" || value === "tabular";
}

/**
 * Missing style settings preserve the historical unstyled PivotTable output.
 * New PivotTables opt into `DEFAULT_NEW_PIVOT_STYLE_OPTIONS` explicitly.
 */
export const DEFAULT_PIVOT_STYLE_OPTIONS: Readonly<PivotStyleOptions> =
  Object.freeze({
    styleId: "none",
    showRowHeaders: true,
    showColumnHeaders: true,
    bandedRows: false,
    bandedColumns: false,
  });

export const DEFAULT_NEW_PIVOT_STYLE_OPTIONS: Readonly<PivotStyleOptions> =
  Object.freeze({
    styleId: "lightGreen",
    showRowHeaders: true,
    showColumnHeaders: true,
    bandedRows: true,
    bandedColumns: false,
  });

export function isPivotStyleId(value: unknown): value is PivotStyleId {
  return value === "none"
    || value === "lightGreen"
    || value === "mediumGreen";
}

export function normalizePivotStyleOptions(
  options: Partial<PivotStyleOptions> | undefined,
): PivotStyleOptions {
  return {
    styleId: isPivotStyleId(options?.styleId)
      ? options.styleId
      : DEFAULT_PIVOT_STYLE_OPTIONS.styleId,
    showRowHeaders: typeof options?.showRowHeaders === "boolean"
      ? options.showRowHeaders
      : DEFAULT_PIVOT_STYLE_OPTIONS.showRowHeaders,
    showColumnHeaders: typeof options?.showColumnHeaders === "boolean"
      ? options.showColumnHeaders
      : DEFAULT_PIVOT_STYLE_OPTIONS.showColumnHeaders,
    bandedRows: typeof options?.bandedRows === "boolean"
      ? options.bandedRows
      : DEFAULT_PIVOT_STYLE_OPTIONS.bandedRows,
    bandedColumns: typeof options?.bandedColumns === "boolean"
      ? options.bandedColumns
      : DEFAULT_PIVOT_STYLE_OPTIONS.bandedColumns,
  };
}

export interface ComputePivotResultInput {
  fields: readonly PivotSourceField[];
  records: readonly PivotRecord[];
  definition: PivotDefinition;
  locale?: string;
  numericBackend?: NumericBackend;
}

export type PivotComputationErrorCode =
  | "invalidDefinition"
  | "duplicateField"
  | "duplicateFilter"
  | "duplicateMeasure"
  | "duplicateSort"
  | "missingMeasure"
  | "unknownMeasure"
  | "unknownField"
  | "unsupportedAggregation"
  | "unsupportedFilter"
  | "unsupportedSort";

export class PivotComputationError extends Error {
  constructor(
    public readonly code: PivotComputationErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "PivotComputationError";
  }
}
