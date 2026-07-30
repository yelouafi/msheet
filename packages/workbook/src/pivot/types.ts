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

export interface PivotMeasure {
  id: PivotMeasureId;
  sourceFieldId: PivotFieldId;
  caption: string;
  summarizeBy: PivotAggregation;
  displayFormat?: string;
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
  | PivotLabelFilter
  | PivotValueFilter
  | PivotRankFilter;

export interface PivotDefinition {
  rowFieldIds: readonly PivotFieldId[];
  columnFieldIds: readonly PivotFieldId[];
  filters: readonly PivotFilter[];
  measures: readonly PivotMeasure[];
  /**
   * Stable row-hierarchy member identities whose descendants are hidden.
   * Missing values retain the historical fully expanded presentation.
   */
  collapsedRowMemberIds?: readonly PivotMemberId[];
  /**
   * Stable column-hierarchy member identities whose descendants are hidden.
   * Missing values retain the historical fully expanded presentation.
   */
  collapsedColumnMemberIds?: readonly PivotMemberId[];
  /**
   * Optional only for backwards compatibility with persisted PivotTables.
   * Missing values retain the historical rows-and-columns behavior.
   */
  grandTotalMode?: PivotGrandTotalMode;
  /**
   * Optional only for backwards compatibility with persisted PivotTables.
   * Missing values retain the historical no-subtotals behavior.
   */
  subtotals?: readonly PivotSubtotalRule[];
  /**
   * Optional only for backwards compatibility with persisted PivotTables.
   * Missing values retain the historical tabular projection.
   */
  reportLayout?: PivotReportLayout;
  /**
   * Optional only for backwards compatibility with persisted PivotTables.
   * Missing values retain the historical repeated tabular item labels.
   */
  repeatItemLabels?: boolean;
  /**
   * Axis fields whose source-backed members remain visible when other field
   * filters leave them without contributing records. Missing values retain
   * the historical data-only member projection.
   */
  showItemsWithNoDataFieldIds?: readonly PivotFieldId[];
  /**
   * Optional only for backwards compatibility with persisted pre-sorting
   * PivotTable definitions. Cloned and newly-authored definitions normalize
   * this to an array.
   */
  sort?: readonly PivotSortRule[];
  /**
   * Semantic PivotTable presentation choices. The renderer owns the palette;
   * missing values preserve the historical unstyled output.
   */
  style?: PivotStyleOptions;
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
  value: CellValue;
}

export interface PivotMemberNode {
  id: PivotMemberId;
  fieldId: PivotFieldId;
  value: CellValue;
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
