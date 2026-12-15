import type { NumericValue } from "./numeric";
import type { CellValue } from "./types";

export type PivotFieldId = string;

export type PivotFilterId = string;

export type PivotMeasureId = string;

export type PivotMemberId = string;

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

export type PivotSubtotalMode = "none" | "automatic";

export interface PivotSubtotalRule {
  fieldId: PivotFieldId;
  mode: PivotSubtotalMode;
}

export type PivotReportLayout = "compact" | "outline" | "tabular";

export type PivotStyleId = "none" | "lightGreen" | "mediumGreen";

export interface PivotStyleOptions {
  styleId: PivotStyleId;
  showRowHeaders: boolean;
  showColumnHeaders: boolean;
  bandedRows: boolean;
  bandedColumns: boolean;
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

/** Fixed presentation palettes shared by renderer and interchange adapter. */
export const PIVOT_TABLE_PALETTES = {
  lightGreen: {
    bandedColumnFill: "#f6fbf3",
    bandedRowFill: "#edf6e9",
    headerFill: "#d9ead3",
    headerText: "#1f2937",
    rowHeaderFill: "#f2f8ef",
    totalFill: "#e2f0d9",
  },
  mediumGreen: {
    bandedColumnFill: "#f2f8ee",
    bandedRowFill: "#e7f1e2",
    headerFill: "#548235",
    headerText: "#ffffff",
    rowHeaderFill: "#e2f0d9",
    totalFill: "#c6e0b4",
  },
} as const;
