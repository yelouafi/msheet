import type { SpreadsheetError } from "./errors";
import type { NumericValue } from "./numeric";
import type { TemporalInputKind } from "./temporal";

export interface CellCoord {
  row: number;
  col: number;
}

export interface CellRef {
  row: number;
  col: number;
  absRow: boolean;
  absCol: boolean;
  sheet?: string;
}

export interface CellRange {
  start: CellCoord;
  end: CellCoord;
  sheet?: string;
}

export interface NamedRange {
  name: string;
  sheetId: string;
  start: CellCoord;
  end: CellCoord;
}

export interface SpreadsheetTableColumn {
  id: string;
  name: string;
  index: number;
  calculatedFormula?: string;
  calculatedFormulaOverrides?: Record<number, true>;
  total?: SpreadsheetTableColumnTotal;
}

export type SpreadsheetTableTotalFunction =
  | "none"
  | "sum"
  | "average"
  | "count"
  | "countNums"
  | "min"
  | "max"
  | "stdDev"
  | "var";

export interface SpreadsheetTableColumnTotal {
  function: SpreadsheetTableTotalFunction;
  customFormula?: string;
}

export type SpreadsheetTableTotalRowCommand = {
  kind: "setTableColumnTotal";
  tableId: string;
  columnIndex: number;
  totalFunction: SpreadsheetTableTotalFunction;
};

export interface SpreadsheetTableFilter {
  criteria: Record<number, WorksheetFilterCriterion>;
  sort?: WorksheetFilterSort;
}

export interface SpreadsheetTableStyleOptions {
  showHeaderRow: boolean;
  showFilterButtons: boolean;
  bandedRows: boolean;
  bandedColumns: boolean;
  firstColumn: boolean;
  lastColumn: boolean;
}

export interface SpreadsheetTable {
  id: string;
  name: string;
  sheetId: string;
  range: CellRange;
  hasHeaders: boolean;
  showTotals?: boolean;
  style?: SpreadsheetTableStyleOptions;
  columns: SpreadsheetTableColumn[];
  filter?: SpreadsheetTableFilter;
}

export interface SheetObjectAnchor {
  cell: CellCoord;
  offsetX: number;
  offsetY: number;
  width: number;
  height: number;
}

export type ChartType =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter";

export type ChartSourceOrientation = "columns" | "rows";

export interface ChartRangeDataSource {
  kind: "range";
  sheetId: string;
  range: CellRange;
  orientation: ChartSourceOrientation;
}

export type ChartDataSource = ChartRangeDataSource;

export type ResolvedChartLabelKind = "cell" | "fallback";

export interface ResolvedChartLabel {
  cell?: CellCoord;
  fallback: string;
  kind: ResolvedChartLabelKind;
  rawText?: string;
  text: string;
}

export interface ResolvedChartDataMapping {
  categoryLabels: ResolvedChartLabel[];
  hasCategoryLabels: boolean;
  hasSeriesLabels: boolean;
  orientation: ChartSourceOrientation;
  seriesLabels: ResolvedChartLabel[];
  valueCells: CellCoord[][];
  valueRange: CellRange;
}

export interface ResolvedChartSeries {
  color?: string;
  label?: ResolvedChartLabel;
  name: string;
  sourceIndex?: number;
  valueCells?: CellCoord[];
  values: Array<number | null>;
}

export interface ResolvedChartData {
  categories: string[];
  categoryLabels?: ResolvedChartLabel[];
  mapping?: ResolvedChartDataMapping;
  source: ChartDataSource;
  series: ResolvedChartSeries[];
}

export interface ChartSeriesStyle {
  color?: string;
}

export interface ChartRangeReference {
  range: CellRange;
  sheetId: string;
}

export interface ChartCellReference {
  cell: CellCoord;
  sheetId: string;
}

export interface ChartSeriesSpec {
  color?: string;
  name?: string;
  nameSource?: ChartCellReference;
  sourceIndex?: number;
  valuesSource?: ChartRangeReference;
}

export interface ChartSheetObjectSpec {
  categorySource?: ChartRangeReference;
  // Per-category colors; drives slice colors on circular (pie/doughnut) charts.
  categoryStyles?: ChartSeriesStyle[];
  dataLabels?: boolean;
  series?: ChartSeriesSpec[];
  seriesStyles?: ChartSeriesStyle[];
  showCategoryAxis?: boolean;
  showGridlines?: boolean;
  showLegend?: boolean;
  showValueAxis?: boolean;
  source?: ChartDataSource;
  title?: string;
  type?: ChartType;
}

export interface ChartSheetObject {
  id: string;
  kind: "chart";
  name: string;
  sheetId: string;
  anchor: SheetObjectAnchor;
  zIndex: number;
  chart?: ChartSheetObjectSpec;
}

export type SheetObject = ChartSheetObject;

export type WorksheetFilterValue = string | number | boolean;
export type WorksheetColorTarget = "bgColor" | "textColor";

export type WorksheetFilterLeafCriterion =
  | {
      type:
        | "equals"
        | "notEquals"
        | "contains"
        | "notContains"
        | "beginsWith"
        | "notBeginsWith"
        | "endsWith"
        | "notEndsWith";
      value: WorksheetFilterValue;
    }
  | {
      type: "blank" | "nonBlank";
    }
  | {
      type: "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual";
      value: number;
    }
  | {
      type:
        | "dateEquals"
        | "dateNotEquals"
        | "dateBefore"
        | "dateOnOrBefore"
        | "dateAfter"
        | "dateOnOrAfter";
      value: number;
    }
  | {
      type: "color";
      target: WorksheetColorTarget;
      color?: string;
    };

export type WorksheetFilterCriterion =
  | WorksheetFilterLeafCriterion
  | {
      type: "compound";
      operator: "and" | "or";
      criteria: [WorksheetFilterLeafCriterion, WorksheetFilterLeafCriterion];
    }
  | {
      type: "oneOf";
      values: WorksheetFilterValue[];
      includeBlank?: boolean;
    };

export type WorksheetFilterSort =
  | {
      kind: "value";
      col: number;
      order: "asc" | "desc";
    }
  | {
      kind: "color";
      col: number;
      target: WorksheetColorTarget;
      color?: string;
    };

export interface WorksheetFilter {
  range: CellRange;
  criteria: Record<number, WorksheetFilterCriterion>;
  sort?: WorksheetFilterSort;
}

export type WorksheetFilterTarget =
  | {
      kind: "range";
      sheetId: string;
    }
  | {
      kind: "table";
      sheetId: string;
      tableId: string;
    };

export interface WorksheetFilterRegion {
  target: WorksheetFilterTarget;
  filter: WorksheetFilter;
}

export type CellValue = string | NumericValue | boolean | SpreadsheetError | null;

export interface SpillAnchorState {
  kind: "anchor";
  width: number;
  height: number;
}

export interface SpillChildState {
  kind: "child";
  anchor: CellCoord;
}

export type SpillState = SpillAnchorState | SpillChildState;

export type BorderLineStyle = "solid" | "dotted" | "dashed" | "double";

export interface BorderStyle {
  color: string;
  width: number;
  lineStyle: BorderLineStyle;
}

export interface BorderContribution {
  style: BorderStyle;
  order: number;
}

export interface BorderEdge {
  start?: BorderContribution;
  end?: BorderContribution;
}

export type CellWrapStyle = "overflow" | "wrap" | "clip";

export interface CellFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  fontFamily?: string;
  fontSize?: number;
  textColor?: string;
  bgColor?: string;
  align?: "left" | "center" | "right";
  verticalAlign?: "top" | "middle" | "bottom";
  wrapStyle?: CellWrapStyle;
  displayFormat?: string;
  displayFormatSource?: "auto";
  dataBar?: CellFormatDataBar;
}

export interface CellFormatDataBar {
  color: string;
  ratio: number;
  axisRatio: number;
  axisColor: string;
  direction: "positive" | "negative";
  showValue: boolean;
}

export type ConditionalFormatCellValueOperator =
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual"
  | "equalTo"
  | "notEqualTo"
  | "between"
  | "notBetween";

export type ConditionalFormatTextOperator =
  | "contains"
  | "notContains"
  | "beginsWith"
  | "endsWith"
  | "equalTo";

export type ConditionalFormatBlankOperator = "blank" | "nonBlank";

export type ConditionalFormatErrorOperator = "error" | "nonError";

export type ConditionalFormatDuplicateValueOperator = "duplicate" | "unique";

export type ConditionalFormatRankedValueDirection = "top" | "bottom";
export type ConditionalFormatRankedValueMode = "count" | "percent";

export type ConditionalFormatAverageValueOperator =
  | "aboveAverage"
  | "belowAverage"
  | "atOrAboveAverage"
  | "atOrBelowAverage";

export type ConditionalFormatRelativeDateOperator =
  | "today"
  | "yesterday"
  | "tomorrow"
  | "last7Days"
  | "lastWeek"
  | "thisWeek"
  | "nextWeek"
  | "lastMonth"
  | "thisMonth"
  | "nextMonth";

export type ConditionalFormatDateOperator =
  | "dateIs"
  | "dateBefore"
  | "dateOnOrBefore"
  | "dateAfter"
  | "dateOnOrAfter"
  | ConditionalFormatRelativeDateOperator;

export interface ConditionalFormatFormulaOperand {
  kind: "formula";
  formula: string;
}

export type ConditionalFormatNumberOperand = number | ConditionalFormatFormulaOperand;
export type ConditionalFormatTextOperand = string | ConditionalFormatFormulaOperand;
export type ConditionalFormatColorScaleStop =
  | { type: "min" }
  | { type: "mid" }
  | { type: "max" }
  | { type: "number"; value: number }
  | { type: "percent"; value: number }
  | { type: "percentile"; value: number }
  | { type: "formula"; value: ConditionalFormatFormulaOperand };
export type ConditionalFormatDataBarStop = Exclude<
  ConditionalFormatColorScaleStop,
  { type: "mid" }
>;

export type ConditionalFormatCondition =
  | {
      type: "cellValue";
      operator: Exclude<ConditionalFormatCellValueOperator, "between" | "notBetween">;
      value: ConditionalFormatNumberOperand;
    }
  | {
      type: "cellValue";
      operator: Extract<ConditionalFormatCellValueOperator, "between" | "notBetween">;
      value: ConditionalFormatNumberOperand;
      value2: ConditionalFormatNumberOperand;
    }
  | {
      type: "text";
      operator: ConditionalFormatTextOperator;
      value: ConditionalFormatTextOperand;
    }
  | {
      type: "blank";
      operator: ConditionalFormatBlankOperator;
    }
  | {
      type: "error";
      operator: ConditionalFormatErrorOperator;
    }
  | {
      type: "duplicateValues";
      operator: ConditionalFormatDuplicateValueOperator;
    }
  | {
      type: "colorScale";
      minColor: string;
      min?: ConditionalFormatColorScaleStop;
      midColor?: string;
      mid?: ConditionalFormatColorScaleStop;
      maxColor: string;
      max?: ConditionalFormatColorScaleStop;
    }
  | {
      type: "dataBar";
      color: string;
      negativeColor?: string;
      axisColor?: string;
      min?: ConditionalFormatDataBarStop;
      max?: ConditionalFormatDataBarStop;
      showValue?: boolean;
    }
  | {
      type: "rankedValues";
      direction: ConditionalFormatRankedValueDirection;
      mode: ConditionalFormatRankedValueMode;
      value: number;
    }
  | {
      type: "averageValues";
      operator: ConditionalFormatAverageValueOperator;
    }
  | {
      type: "formula";
      formula: string;
    }
  | {
      type: "date";
      operator: Exclude<ConditionalFormatDateOperator, ConditionalFormatRelativeDateOperator>;
      value: ConditionalFormatNumberOperand;
    }
  | {
      type: "date";
      operator: ConditionalFormatRelativeDateOperator;
    };

export interface ConditionalFormatRule {
  id: string;
  ranges: CellRange[];
  priority: number;
  stopIfTrue?: boolean;
  condition: ConditionalFormatCondition;
  format: CellFormat;
}

export type CellSource =
  | {
      kind: "text";
    }
  | {
      kind: "number";
      fractionDigits: number;
      isPercent: boolean;
    }
  | {
      kind: "boolean";
    }
  | {
      kind: "temporal";
      temporalKind: TemporalInputKind;
    }
  | {
      kind: "formula";
    };

export interface CellData {
  input: string;
  value: CellValue;
  source?: CellSource;
  format?: CellFormat;
  spill?: SpillState;
}

export interface MergeRegion {
  start: CellCoord;
  end: CellCoord;
}

export interface Worksheet {
  id: string;
  name: string;
  cells: Record<string, CellData>;
  borderEdges: Record<string, BorderEdge>;
  merges: Record<string, MergeRegion>;
  columnWidths: Record<number, number>;
  rowHeights: Record<number, number>;
  /**
   * Manual row/column hide state. Filter-hidden rows live in `filteredRows`
   * so filters can be cleared without un-hiding manually hidden rows.
   */
  hiddenColumns?: Record<number, boolean>;
  hiddenRows?: Record<number, boolean>;
  filteredRows?: Record<number, boolean>;
  frozenRows?: number;
  frozenColumns?: number;
  filters?: WorksheetFilter;
  conditionalFormats?: ConditionalFormatRule[];
}

export interface SelectionRange {
  start: CellCoord;
  end: CellCoord;
}

export interface SelectionState {
  activeCell: CellCoord;
  ranges: SelectionRange[];
}
