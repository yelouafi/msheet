import type {
  NumericBackend,
  NumericValue,
} from "@msheet/core/numeric";
import type { CellValue } from "@msheet/core/types";

export type PivotFieldId = string;
export type PivotFilterId = string;
export type PivotMeasureId = string;
export type PivotMemberId = string;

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

export type PivotAggregation =
  | "sum"
  | "count"
  | "countNumbers"
  | "average"
  | "min"
  | "max";

export type PivotPercentageValueCalculationKind =
  | "percentOfGrandTotal"
  | "percentOfRowTotal"
  | "percentOfColumnTotal"
  | "percentOfParentRowTotal"
  | "percentOfParentColumnTotal"
  | "percentDifferenceFrom"
  | "percentRunningTotal";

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

export type PivotValueCalculationBaseItem =
  | { kind: "previous" }
  | { kind: "next" }
  | { kind: "item"; value: CellValue };

export type PivotBaseItemValueCalculation =
  | {
      kind: "differenceFrom";
      baseFieldId: PivotFieldId;
      baseItem: PivotValueCalculationBaseItem;
    }
  | {
      kind: "percentDifferenceFrom";
      baseFieldId: PivotFieldId;
      baseItem: PivotValueCalculationBaseItem;
    };

export type PivotBaseFieldValueCalculation =
  | PivotBaseItemValueCalculation
  | {
      kind: "runningTotal";
      baseFieldId: PivotFieldId;
    }
  | {
      kind: "percentRunningTotal";
      baseFieldId: PivotFieldId;
    }
  | {
      kind: "rankSmallestToLargest";
      baseFieldId: PivotFieldId;
    }
  | {
      kind: "rankLargestToSmallest";
      baseFieldId: PivotFieldId;
    };

export type PivotValueCalculation =
  | { kind: "normal" }
  | {
      kind: Exclude<
        PivotPercentageValueCalculationKind,
        "percentDifferenceFrom" | "percentRunningTotal"
      >;
    }
  | PivotBaseFieldValueCalculation;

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

export type PivotDateGroupingLevel =
  | "year"
  | "quarter"
  | "month"
  | "day";

export interface PivotDateGroupingRule {
  fieldId: PivotFieldId;
  levels: readonly PivotDateGroupingLevel[];
}

export interface PivotNumericGroupingRule {
  fieldId: PivotFieldId;
  start: NumericValue;
  end: NumericValue;
  step: NumericValue;
}

export interface PivotManualGroup {
  id: string;
  name: string;
  items: readonly CellValue[];
}

export interface PivotManualGroupingRule {
  fieldId: PivotFieldId;
  fieldName: string;
  groups: readonly PivotManualGroup[];
}

export interface PivotMeasure {
  id: PivotMeasureId;
  sourceFieldId: PivotFieldId;
  caption: string;
  summarizeBy: PivotAggregation;
  displayFormat?: string;
  /** Omit, or use `{ kind: "normal" }`, to expose the base aggregate unchanged. */
  valueCalculation?: PivotValueCalculation;
}

export type PivotSortDirection = "ascending" | "descending";

export type PivotGrandTotalMode =
  | "rowsAndColumns"
  | "rowsOnly"
  | "columnsOnly"
  | "off";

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

export type PivotSubtotalMode = "none" | "automatic";

export interface PivotSubtotalRule {
  fieldId: PivotFieldId;
  mode: PivotSubtotalMode;
}

export function isPivotSubtotalMode(
  value: unknown,
): value is PivotSubtotalMode {
  return value === "none" || value === "automatic";
}

export type PivotReportLayout = "compact" | "outline" | "tabular";

export const DEFAULT_PIVOT_REPORT_LAYOUT: PivotReportLayout = "tabular";
export const DEFAULT_PIVOT_REPEAT_ITEM_LABELS = true;

export function isPivotReportLayout(
  value: unknown,
): value is PivotReportLayout {
  return value === "compact" || value === "outline" || value === "tabular";
}

export type PivotStyleId = "none" | "lightGreen" | "mediumGreen";

export interface PivotStyleOptions {
  styleId: PivotStyleId;
  showRowHeaders: boolean;
  showColumnHeaders: boolean;
  bandedRows: boolean;
  bandedColumns: boolean;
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

export type PivotSortBy =
  | {
      kind: "label";
    }
  | {
      kind: "value";
      measureId: PivotMeasureId;
    };

export interface PivotSortRule {
  fieldId: PivotFieldId;
  direction: PivotSortDirection;
  by: PivotSortBy;
}

export type PivotItemFilterMode = "include" | "exclude";

export interface PivotItemFilter {
  id: PivotFilterId;
  kind: "items";
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  items: readonly CellValue[];
}

/**
 * A member-selection filter attached to a row or column field.
 *
 * This is intentionally distinct from `PivotItemFilter`: `items` filters own
 * placement in the PivotTable's report-filter area, while `axisItems` filters
 * power the member checklist in an axis-field dropdown.
 */
export interface PivotAxisItemFilter {
  id: PivotFilterId;
  kind: "axisItems";
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  items: readonly CellValue[];
}

/**
 * A source-field member filter owned by a floating slicer sheet object.
 *
 * Unlike report and axis filters, its placement and selection are managed by
 * the slicer lifecycle rather than by the PivotTable field list.
 */
export interface PivotSlicerItemFilter {
  id: PivotFilterId;
  kind: "slicerItems";
  slicerId: string;
  fieldId: PivotFieldId;
  mode: PivotItemFilterMode;
  items: readonly CellValue[];
}

export type PivotLabelFilterOperator =
  | "equals"
  | "notEquals"
  | "beginsWith"
  | "endsWith"
  | "contains"
  | "doesNotContain";

export interface PivotLabelFilter {
  id: PivotFilterId;
  kind: "label";
  fieldId: PivotFieldId;
  operator: PivotLabelFilterOperator;
  value: string;
}

export type PivotValueFilterOperator =
  | "equals"
  | "notEquals"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual"
  | "between"
  | "notBetween";

export interface PivotValueFilter {
  id: PivotFilterId;
  kind: "value";
  fieldId: PivotFieldId;
  measureId: PivotMeasureId;
  operator: PivotValueFilterOperator;
  value: NumericValue;
  secondValue?: NumericValue;
}

export type PivotRankFilterDirection = "top" | "bottom";

export interface PivotRankFilter {
  id: PivotFilterId;
  kind: "rank";
  fieldId: PivotFieldId;
  measureId: PivotMeasureId;
  direction: PivotRankFilterDirection;
  count: number;
}

export type PivotFilter =
  | PivotItemFilter
  | PivotAxisItemFilter
  | PivotSlicerItemFilter
  | PivotLabelFilter
  | PivotValueFilter
  | PivotRankFilter;

/**
 * Sparse authoring input. Workbook boundaries expand omitted presentation
 * options into `NormalizedPivotDefinition` before storing or computing.
 */
export interface PivotDefinition {
  rowFieldIds: readonly PivotFieldId[];
  columnFieldIds: readonly PivotFieldId[];
  filters: readonly PivotFilter[];
  measures: readonly PivotMeasure[];
  /**
   * Stable row-hierarchy member identities whose descendants are hidden.
   * Omit for a fully expanded presentation.
   */
  collapsedRowMemberIds?: readonly PivotMemberId[];
  /**
   * Stable column-hierarchy member identities whose descendants are hidden.
   * Omit for a fully expanded presentation.
   */
  collapsedColumnMemberIds?: readonly PivotMemberId[];
  /** Omit to show grand totals for rows and columns. */
  grandTotalMode?: PivotGrandTotalMode;
  /** Omit for no automatic subtotals. */
  subtotals?: readonly PivotSubtotalRule[];
  /** Omit for tabular layout. */
  reportLayout?: PivotReportLayout;
  /** Omit to repeat tabular item labels. */
  repeatItemLabels?: boolean;
  /**
   * Calendar hierarchies derived from date or date-time axis fields.
   * Omit to keep source date members ungrouped.
   */
  dateGroupings?: readonly PivotDateGroupingRule[];
  /**
   * Numeric intervals derived from number fields placed on an axis.
   * Omit to keep source numeric members ungrouped.
   */
  numericGroupings?: readonly PivotNumericGroupingRule[];
  /**
   * User-authored item rollups derived from fields placed on an axis.
   * Omit to keep source members ungrouped.
   */
  manualGroupings?: readonly PivotManualGroupingRule[];
  /**
   * Axis fields whose source-backed members remain visible when other field
   * filters leave them without contributing records. Omit for a data-only
   * member projection.
   */
  showItemsWithNoDataFieldIds?: readonly PivotFieldId[];
  /** Omit to retain source member order. */
  sort?: readonly PivotSortRule[];
  /**
   * Semantic PivotTable presentation choices. The renderer owns the palette;
   * omit for the default unstyled output.
   */
  style?: PivotStyleOptions;
}

/**
 * Canonical in-memory PivotTable definition.
 *
 * Public authoring inputs may omit presentation properties. Workbook
 * boundaries normalize them once so runtime code never infers defaults.
 */
export interface NormalizedPivotDefinition {
  rowFieldIds: readonly PivotFieldId[];
  columnFieldIds: readonly PivotFieldId[];
  filters: readonly PivotFilter[];
  measures: readonly PivotMeasure[];
  collapsedRowMemberIds: readonly PivotMemberId[];
  collapsedColumnMemberIds: readonly PivotMemberId[];
  grandTotalMode: PivotGrandTotalMode;
  subtotals: readonly PivotSubtotalRule[];
  reportLayout: PivotReportLayout;
  repeatItemLabels: boolean;
  dateGroupings: readonly PivotDateGroupingRule[];
  numericGroupings: readonly PivotNumericGroupingRule[];
  manualGroupings: readonly PivotManualGroupingRule[];
  showItemsWithNoDataFieldIds: readonly PivotFieldId[];
  sort: readonly PivotSortRule[];
  style: PivotStyleOptions;
}

export interface ComputePivotResultInput {
  fields: readonly PivotSourceField[];
  records: readonly PivotRecord[];
  definition: PivotDefinition;
  locale?: string;
  numericBackend?: NumericBackend;
}

export interface PivotMemberReference {
  fieldId: PivotFieldId;
  memberId: PivotMemberId;
  /** Stable identity of this member within its effective field. */
  memberKey: string;
  /** Semantic value used by filters and value calculations. */
  value: CellValue;
  /** Presentation value safe for direct result consumers. */
  displayValue: CellValue;
}

export interface PivotMemberNode {
  id: PivotMemberId;
  fieldId: PivotFieldId;
  /** Stable identity of this member within its effective field. */
  memberKey: string;
  /** Semantic value used by filters and value calculations. */
  value: CellValue;
  /** Presentation value safe for direct result consumers. */
  displayValue: CellValue;
  recordCount: number;
  children: readonly PivotMemberNode[];
}

export interface PivotSemanticCoordinates {
  row: readonly PivotMemberReference[];
  column: readonly PivotMemberReference[];
  measureId: PivotMeasureId;
}

export type PivotResultValueRole =
  | "value"
  | "rowSubtotal"
  | "columnSubtotal"
  | "subtotal"
  | "rowGrandTotal"
  | "columnGrandTotal"
  | "grandTotal";

export interface PivotResultCell {
  value: CellValue;
  role: PivotResultValueRole;
  coordinates: PivotSemanticCoordinates;
  sourceRecordCount: number;
  nonBlankValueCount: number;
  numericValueCount: number;
}

export interface PivotResult {
  rowTree: readonly PivotMemberNode[];
  columnTree: readonly PivotMemberNode[];
  measures: readonly PivotMeasure[];
  cells: readonly PivotResultCell[];
  /**
   * Precomputed hierarchy aggregates used by presentation-only projections
   * such as collapsed row or column groups. These remain stable across
   * expansion state.
   */
  groupCells: readonly PivotResultCell[];
  sourceRecordCount: number;
  includedRecordCount: number;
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
