import type {ColorSpec, ResolvedColor} from "@msheet/color";
export type {ColorSpec, ResolvedColor, ColorTheme, ColorThemeSlot} from "@msheet/color";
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
  /** Omitted by legacy documents; an omitted scope is workbook-wide. */
  scope?: NamedRangeScope;
  /** Stable semantic owner when this range materializes a generated report. */
  source?: PivotTableResultReference;
  /** Retains the name after its target was structurally deleted. */
  referenceError?: "#REF!";
  /** Canonical formula for a general defined name. Omitted for rectangular ranges. */
  refersTo?: string;
  /** Cell against which relative references in `refersTo` were authored. */
  baseCell?: CellCoord;
  /** Optional Name Manager annotation. */
  comment?: string;
}

export type NamedRangeScope =
  | { kind: "workbook" }
  | { kind: "worksheet"; sheetId: string };

export interface PivotTableResultReference {
  kind: "pivotTableResult";
  pivotTableId: string;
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
  /** Absolute sheet rows excluded when this filter was last applied. */
  hiddenRows?: Readonly<Record<number, true>>;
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
  | "scatter"
  | "bubble";

export type ChartSourceOrientation = "columns" | "rows";
export type ChartAxisGroup = "primary" | "secondary";
export type ChartBlankCellMode = "gap" | "zero" | "connect";

export interface ChartRangeDataSource {
  kind: "range";
  sheetId: string;
  range: CellRange;
  orientation: ChartSourceOrientation;
}

export interface ChartTableDataSource {
  kind: "table";
  tableId: string;
  /** Stable table-column ids, in chart order. Omit to use every column. */
  columnIds?: string[];
  includeTotals?: boolean;
  orientation: ChartSourceOrientation;
}

export interface ChartNamedRangeDataSource {
  kind: "namedRange";
  name: string;
  /** Omit for worksheet-first lookup; set to retain an exact name scope. */
  scope?: NamedRangeScope;
  orientation: ChartSourceOrientation;
}

export interface ChartPivotTableResultDataSource
  extends PivotTableResultReference {
  orientation: ChartSourceOrientation;
}

export type ChartDataSource =
  | ChartRangeDataSource
  | ChartTableDataSource
  | ChartNamedRangeDataSource
  | ChartPivotTableResultDataSource;

export interface ChartDataOptions {
  blankCellMode?: ChartBlankCellMode;
  includeFilteredRows?: boolean;
  includeHiddenColumns?: boolean;
  includeHiddenRows?: boolean;
}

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
  bubbleSizeCells?: CellCoord[][];
  hasCategoryLabels: boolean;
  hasSeriesLabels: boolean;
  orientation: ChartSourceOrientation;
  seriesLabels: ResolvedChartLabel[];
  xValueCells?: CellCoord[][];
  valueCells: CellCoord[][];
  valueRange: CellRange;
}

export interface ResolvedChartSeries {
  axisGroup?: ChartAxisGroup;
  bubbleSizeCells?: CellCoord[];
  bubbleSizes?: Array<number | null>;
  chartType?: ChartType;
  color?: string;
  label?: ResolvedChartLabel;
  name: string;
  /** Original logical point positions retained after visibility projection. */
  pointIndexes?: number[];
  /** Stable index of the authoring series spec that owns presentation. */
  presentationIndex?: number;
  /** Stable semantic identity when a source can dynamically reorder series. */
  semanticKey?: string;
  sourceIndex?: number;
  valueCells?: CellCoord[];
  values: Array<number | null>;
  xValueCells?: CellCoord[];
  xValues?: Array<number | null>;
}

export interface ResolvedChartData {
  categories: string[];
  /** Original logical category positions retained after visibility projection. */
  categoryIndexes?: number[];
  categoryLabels?: ResolvedChartLabel[];
  mapping?: ResolvedChartDataMapping;
  source: ChartDataSource;
  series: ResolvedChartSeries[];
}

export interface ChartFillStyle {
  color?: string;
  transparency?: number;
}

export type ChartLineDashStyle =
  | "solid"
  | "dash"
  | "dot"
  | "dashDot"
  | "longDash";

export interface ChartLineStyle {
  color?: string;
  dash?: ChartLineDashStyle;
  transparency?: number;
  width?: number;
}

export type ChartMarkerShape =
  | "automatic"
  | "circle"
  | "dash"
  | "diamond"
  | "dot"
  | "none"
  | "plus"
  | "square"
  | "star"
  | "triangle"
  | "x";

export interface ChartMarkerStyle {
  fill?: ChartFillStyle;
  line?: ChartLineStyle;
  shape?: ChartMarkerShape;
  size?: number;
}

export interface ChartSeriesStyle {
  color?: string;
  fill?: ChartFillStyle;
  line?: ChartLineStyle;
  marker?: ChartMarkerStyle;
}

export interface ChartTextStyle {
  bold?: boolean;
  color?: string;
  fontFamily?: string;
  fontSize?: number;
  italic?: boolean;
}

export interface ChartTextSpec {
  source?: ChartCellReference;
  style?: ChartTextStyle;
  text?: string;
}

export interface ChartTitleOptions {
  position?: "above" | "overlay";
  source?: ChartCellReference;
  style?: ChartTextStyle;
}

export interface ChartGridlineStyle {
  line?: ChartLineStyle;
}

export interface ChartAxisSpec {
  axisType?: "auto" | "category" | "date" | "value";
  crossesAt?: "auto" | "maximum" | "minimum" | "zero" | number;
  labelRotation?: number;
  logarithmic?: boolean;
  logBase?: number;
  majorGridlines?: ChartGridlineStyle;
  majorUnit?: number;
  maximum?: number;
  minimum?: number;
  minorGridlines?: ChartGridlineStyle;
  minorUnit?: number;
  numberFormat?: string;
  position?: "bottom" | "left" | "right" | "top";
  reverse?: boolean;
  title?: ChartTextSpec;
}

export interface ChartAxesSpec {
  primaryCategory?: ChartAxisSpec;
  primaryValue?: ChartAxisSpec;
  secondaryCategory?: ChartAxisSpec;
  secondaryValue?: ChartAxisSpec;
}

export interface ChartLegendSpec {
  overlay?: boolean;
  position?: "bottom" | "left" | "right" | "top" | "topRight";
  style?: ChartTextStyle;
}

export interface ChartDataLabelsSpec {
  numberFormat?: string;
  position?:
    | "auto"
    | "bestFit"
    | "callout"
    | "center"
    | "insideBase"
    | "insideEnd"
    | "outsideEnd";
  separator?: string;
  showCategoryName?: boolean;
  showLegendKey?: boolean;
  showPercentage?: boolean;
  showSeriesName?: boolean;
  showValue?: boolean;
  style?: ChartTextStyle;
}

export interface ChartAreaStyle {
  fill?: ChartFillStyle;
  line?: ChartLineStyle;
}

export interface ChartStyleSpec {
  chartArea?: ChartAreaStyle;
  palette?: string[];
  plotArea?: ChartAreaStyle;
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
  axisGroup?: ChartAxisGroup;
  bubbleSizeSource?: ChartRangeReference;
  chartType?: ChartType;
  color?: string;
  name?: string;
  nameSource?: ChartCellReference;
  /** Stable semantic identity for source-generated series presentation. */
  semanticKey?: string;
  sourceIndex?: number;
  /** Projected values line identifying an ordinary source-generated series. */
  sourceLine?: ChartRangeReference;
  style?: ChartSeriesStyle;
  valuesSource?: ChartRangeReference;
  xValuesSource?: ChartRangeReference;
}

/** A category style keyed by its category line, or by position when it has none. */
export interface ChartCategoryStyle extends ChartSeriesStyle {
  /** The category's cells across the series axis; identifies ordinary source-generated categories. */
  sourceLine?: ChartRangeReference;
}

export interface ChartSheetObjectSpec {
  axes?: ChartAxesSpec;
  categorySource?: ChartRangeReference;
  // Per-category colors; drives slice colors on circular (pie/doughnut) charts.
  categoryStyles?: ChartCategoryStyle[];
  dataLabelOptions?: ChartDataLabelsSpec;
  dataLabels?: boolean;
  dataOptions?: ChartDataOptions;
  legend?: ChartLegendSpec;
  /**
   * Marks a chart as a PivotChart. Field state remains owned by the referenced
   * PivotTable in `source`; this marker only selects PivotChart presentation
   * and lifecycle semantics.
   */
  pivotChart?: boolean;
  series?: ChartSeriesSpec[];
  seriesStyles?: ChartSeriesStyle[];
  showCategoryAxis?: boolean;
  showGridlines?: boolean;
  showLegend?: boolean;
  showTitle?: boolean;
  showValueAxis?: boolean;
  source?: ChartDataSource;
  style?: ChartStyleSpec;
  title?: string;
  titleOptions?: ChartTitleOptions;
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

/**
 * Durable, package-neutral configuration for a Pivot slicer.
 *
 * Member keys are canonical workbook identities. An omitted selection means
 * every member is selected, so no slicer filter is active.
 */
export interface PivotSlicerSheetObjectSpec {
  sourceId: string;
  fieldId: string;
  pivotTableIds: readonly string[];
  presentation?: "list" | "timeline";
  selectedMemberKeys?: readonly string[];
  timelineLevel?: PivotTimelineLevel;
}

export type PivotTimelineLevel = "year" | "quarter" | "month" | "day";

export interface PivotSlicerSheetObject {
  id: string;
  kind: "slicer";
  name: string;
  sheetId: string;
  anchor: SheetObjectAnchor;
  zIndex: number;
  /** Keeps generic sheet-object consumers source-compatible with chart reads. */
  chart?: never;
  slicer: PivotSlicerSheetObjectSpec;
}

export type SheetImageContentType = "image/png" | "image/jpeg" | "image/gif";

/**
 * Durable image payload used by embedded worksheet pictures.
 *
 * `data` is canonical base64 without a data-URL prefix. Keeping the payload
 * text based makes native workbook persistence JSON-safe while `contentType`
 * remains restricted to formats that can be rendered safely by the app.
 */
export interface SheetImageSpec {
  contentType: SheetImageContentType;
  data: string;
  description?: string;
  title?: string;
}

export interface ImageSheetObject {
  id: string;
  kind: "image";
  name: string;
  sheetId: string;
  anchor: SheetObjectAnchor;
  zIndex: number;
  /** Keeps generic sheet-object consumers source-compatible with chart reads. */
  chart?: never;
  image: SheetImageSpec;
}

export type SheetObject = ChartSheetObject | PivotSlicerSheetObject | ImageSheetObject;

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

export interface WorksheetFilterDateGroup {
  grouping: "year" | "month" | "day" | "hour" | "minute" | "second";
  year: number;
  month?: number;
  day?: number;
  hour?: number;
  minute?: number;
  second?: number;
}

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
      dateGroups?: WorksheetFilterDateGroup[];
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
  color: ColorSpec;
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
  textColor?: ColorSpec;
  bgColor?: ColorSpec;
  align?: "left" | "center" | "right" | "centerAcrossSelection";
  verticalAlign?: "top" | "middle" | "bottom";
  wrapStyle?: CellWrapStyle;
  indent?: number;
  displayFormat?: string;
  /** Cells are locked by default; this flag only takes effect while worksheet protection is active. */
  locked?: boolean;
  /** Hides the cell formula from formula UI while worksheet protection is active. */
  hiddenFormula?: boolean;
  dataBar?: CellFormatDataBar;
  iconSet?: CellFormatIconSet;
}

export type ConcreteCellFormat = Omit<CellFormat, "textColor" | "bgColor"> & {textColor?: string; bgColor?: string};
export type ResolvedCellFormat = Omit<CellFormat, "textColor" | "bgColor"> & {readonly textColor?: ResolvedColor; readonly bgColor?: ResolvedColor};
export type ResolvedBorderStyle = Omit<BorderStyle, "color"> & {readonly color: ResolvedColor};
export interface ResolvedBorderContribution {readonly style: ResolvedBorderStyle; readonly order: number}
export interface ResolvedBorder {readonly start?: ResolvedBorderContribution; readonly end?: ResolvedBorderContribution}

export interface CellFormatDataBar {
  color: string;
  ratio: number;
  axisRatio: number;
  axisColor: string;
  direction: "positive" | "negative";
  showValue: boolean;
}

export type ConditionalFormatIconSetId =
  | "3Arrows"
  | "3ArrowsGray"
  | "3TrafficLights1"
  | "3TrafficLights2";

/** Derived icon presentation attached to an effective cell format. */
export interface CellFormatIconSet {
  iconSet: ConditionalFormatIconSetId;
  /** Zero-based icon index in the set, ordered from lowest to highest. */
  iconIndex: 0 | 1 | 2;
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
export type ConditionalFormatIconSetThreshold =
  | { type: "number"; value: ConditionalFormatNumberOperand; inclusive?: boolean }
  | { type: "percent"; value: ConditionalFormatNumberOperand; inclusive?: boolean }
  | { type: "percentile"; value: ConditionalFormatNumberOperand; inclusive?: boolean }
  | {
      type: "formula";
      value: ConditionalFormatFormulaOperand;
      inclusive?: boolean;
    };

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
      type: "iconSet";
      iconSet: ConditionalFormatIconSetId;
      /** Low/middle and middle/high cutoffs, in ascending semantic order. */
      thresholds: [ConditionalFormatIconSetThreshold, ConditionalFormatIconSetThreshold];
      reverse?: boolean;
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
  /** Coordinate basis for relative formulas, independent of coverage order.
   * Legacy rules without this field use the first range's top-left coordinate. */
  formulaAnchor?: CellCoord;
  priority: number;
  stopIfTrue?: boolean;
  scope?: ConditionalFormatPivotScope;
  condition: ConditionalFormatCondition;
  format: ConcreteCellFormat;
}

/** Semantic PivotTable target whose concrete grid ranges are workbook-derived. */
export interface ConditionalFormatPivotScope {
  kind: "pivotTableValues";
  pivotTableId: string;
  measureId: string;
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

export type CellHyperlink =
  | {
      kind: "external";
      /** Relationship target such as an https, mailto, or file URI. */
      target: string;
      /** Optional location within the external target, such as an HTML anchor. */
      location?: string;
      tooltip?: string;
      /** OOXML display metadata; visible cell content remains owned by input/value. */
      display?: string;
    }
  | {
      kind: "range";
      sheetId: string;
      range: CellRange;
      tooltip?: string;
      display?: string;
    }
  | {
      kind: "namedRange";
      name: string;
      /** Omit for worksheet-first lookup; set to retain an exact name scope. */
      scope?: NamedRangeScope;
      tooltip?: string;
      display?: string;
    };

export interface CellNote {
  /** Legacy single-author note author; threaded collaboration is modeled separately. */
  author: string;
  /** Plain note text. Rich comment runs are flattened on interchange. */
  text: string;
}

export interface ThreadedCommentPerson {
  /** Stable canonical UUID without OOXML's surrounding braces. */
  id: string;
  displayName: string;
  userId?: string;
  providerId?: string;
}

export interface ThreadedCommentMention {
  /** Stable mention UUID without OOXML's surrounding braces. */
  id: string;
  personId: string;
  /** UTF-16 text offset, matching spreadsheet application string indexing. */
  startIndex: number;
  length: number;
}

export interface ThreadedComment {
  /** Stable comment UUID without OOXML's surrounding braces. */
  id: string;
  /** Reply target within this cell's thread. Omitted for the root comment. */
  parentId?: string;
  personId: string;
  /** Canonical ISO-8601 creation timestamp. */
  createdAt: string;
  text: string;
  done?: boolean;
  mentions?: ThreadedCommentMention[];
}

/** Durable collaboration thread attached to one cell. */
export interface CellCommentThread {
  persons: ThreadedCommentPerson[];
  comments: ThreadedComment[];
}

/** Partial font overrides; absent fields inherit the cell font. */
export interface CellTextRunFont {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly textColor?: ColorSpec;
  readonly vertAlign?: "superscript" | "subscript";
}
export interface CellTextRun {
  readonly text: string;
  readonly font?: CellTextRunFont;
}

export interface CellData {
  input: string;
  value: CellValue;
  source?: CellSource;
  /** Derived only from authored literal content. */
  richText?: readonly CellTextRun[];
  format?: CellFormat;
  spill?: SpillState;
  hyperlink?: CellHyperlink;
  note?: CellNote;
  commentThread?: CellCommentThread;
}

export interface MergeRegion {
  start: CellCoord;
  end: CellCoord;
}

export type PrintOrientation = "portrait" | "landscape";

export type PrintPaperSize =
  | {
      kind: "preset";
      id: "letter" | "legal" | "tabloid" | "a3" | "a4" | "a5";
    }
  | {
      kind: "custom";
      widthMm: number;
      heightMm: number;
    };

export type PrintMargins =
  | {
      kind: "preset";
      id: "normal" | "narrow" | "wide";
    }
  | {
      kind: "custom";
      topMm: number;
      rightMm: number;
      bottomMm: number;
      leftMm: number;
    };

export type PrintScaling =
  | { kind: "actual" }
  | { kind: "percentage"; percentage: number }
  | { kind: "fit-width" }
  | { kind: "fit-height" }
  | { kind: "fit-page" };

/** Inclusive, zero-based worksheet axis range repeated on every printed page. */
export interface WorksheetPrintTitleRange {
  start: number;
  end: number;
}

export type WorksheetHeaderFooterField =
  | { kind: "text"; text: string }
  | { kind: "page-number" }
  | { kind: "page-count" }
  | { kind: "workbook-name" }
  | { kind: "sheet-name" }
  | { kind: "date" }
  | { kind: "time" };

export interface WorksheetHeaderFooterSections {
  left?: WorksheetHeaderFooterField;
  center?: WorksheetHeaderFooterField;
  right?: WorksheetHeaderFooterField;
}

export interface WorksheetHeaderFooter {
  header?: WorksheetHeaderFooterSections;
  footer?: WorksheetHeaderFooterSections;
}

export interface WorksheetPrintSettings {
  orientation: PrintOrientation;
  paperSize: PrintPaperSize;
  margins: PrintMargins;
  scaling: PrintScaling;
  printGridlines: boolean;
  printHeadings: boolean;
  /** Durable worksheet regions used by active-sheet and workbook printing. */
  printArea?: SelectionRange[];
  /** Zero-based rows that start a new printed page. Row zero is never valid. */
  manualRowBreaks?: number[];
  /** Zero-based columns that start a new printed page. Column zero is never valid. */
  manualColumnBreaks?: number[];
  /** Inclusive worksheet rows repeated at the top of every printed page. */
  repeatRows?: WorksheetPrintTitleRange;
  /** Inclusive worksheet columns repeated at the left of every printed page. */
  repeatColumns?: WorksheetPrintTitleRange;
  /** Optional left, center, and right fields rendered in page header/footer bands. */
  headerFooter?: WorksheetHeaderFooter;
}

export interface WorksheetProtectionPermissions {
  selectLockedCells: boolean;
  selectUnlockedCells: boolean;
  formatCells: boolean;
  formatColumns: boolean;
  formatRows: boolean;
  insertColumns: boolean;
  insertRows: boolean;
  insertHyperlinks: boolean;
  deleteColumns: boolean;
  deleteRows: boolean;
  sort: boolean;
  autoFilter: boolean;
  pivotTables: boolean;
  editObjects: boolean;
  editScenarios: boolean;
}

/** Compatibility verifier metadata. It is edit-safety metadata, not workbook encryption. */
export type WorksheetProtectionVerifier =
  | {
      kind: "legacy";
      /** Producer-supplied 16-bit verifier, represented as hexadecimal. */
      hash: string;
    }
  | {
      kind: "modern";
      algorithm: string;
      hashValue: string;
      saltValue: string;
      spinCount: number;
    };

export type WorksheetEditableRangeAccess =
  | { kind: "open" }
  | { kind: "password"; verifier: WorksheetProtectionVerifier };

export interface WorksheetEditableRange {
  name: string;
  ranges: SelectionRange[];
  access: WorksheetEditableRangeAccess;
}

/**
 * Durable worksheet edit-safety policy. Hosts decide whether restrictions are
 * warning-only or enforced; this record never represents file encryption.
 */
export interface WorksheetProtection {
  permissions: WorksheetProtectionPermissions;
  verifier?: WorksheetProtectionVerifier;
  editableRanges?: WorksheetEditableRange[];
}

export type DataValidationInvalidBehavior = "allow" | "warn" | "reject";

export type DataValidationNumericMode = "wholeNumber" | "decimal" | "date" | "time" | "textLength";

export type DataValidationComparisonOperator =
  | "equal"
  | "notEqual"
  | "greaterThan"
  | "lessThan"
  | "greaterThanOrEqual"
  | "lessThanOrEqual"
  | "between"
  | "notBetween";

export interface DataValidationMessage {
  title?: string;
  message?: string;
}

export interface DataValidationLiteralOperand {
  kind: "literal";
  value: number;
}

export interface DataValidationFormulaOperand {
  kind: "formula";
  /** Canonical workbook formula syntax, including the leading equals sign. */
  formula: string;
}

export type DataValidationOperand =
  | DataValidationLiteralOperand
  | DataValidationFormulaOperand;

export type DataValidationBrokenRangeSourceCode = "deletedRange";

export type DataValidationListSource =
  | { kind: "literal"; values: string[] }
  | { kind: "reference"; formula: string }
  | { kind: "namedRange"; name: string };

export type DataValidationCondition =
  | {
      kind: "list";
      source: DataValidationListSource;
      /** Basis for relative list references; required for reference sources. */
      formulaAnchor?: CellCoord;
      /** @deprecated Use source.values for literal list rules. */
      values?: string[];
    }
  | { kind: "boolean" }
  | {
      kind: "number";
      mode: DataValidationNumericMode;
      operator: DataValidationComparisonOperator;
      operand: DataValidationOperand;
      operand2?: DataValidationOperand;
      /** Coordinate against which relative references in formula operands are interpreted. */
      formulaAnchor?: CellCoord;
    }
  | {
      kind: "customFormula";
      /** Canonical workbook formula syntax, including the leading equals sign. */
      formula: string;
      /** Coordinate against which relative references in the formula are interpreted. */
      formulaAnchor: CellCoord;
    };

export type DataValidationPresentation = {
  kind: "checkbox";
};

export interface DataValidationRule {
  id: string;
  ranges: SelectionRange[];
  condition: DataValidationCondition;
  presentation?: DataValidationPresentation;
  invalidBehavior: DataValidationInvalidBehavior;
  allowBlank: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
}

export type WorksheetVisibility = "visible" | "hidden";

export type WorksheetOutlineAxis = "row" | "column";

/**
 * Durable worksheet outline metadata. Groups may be disjoint or strictly
 * nested, but partially-overlapping groups are invalid.
 */
export interface WorksheetOutlineGroup {
  id: string;
  start: number;
  end: number;
  collapsed: boolean;
}

/** Inclusive worksheet-space axis formatting, independent of finite grid size. */
export interface AxisFormatRun {
  start: number;
  end: number;
  format: CellFormat;
}

export interface Worksheet {
  id: string;
  name: string;
  /** Worksheet tab visibility. Legacy documents without this field are visible. */
  visibility?: WorksheetVisibility;
  /** Interactive worksheet gridline visibility. Legacy documents show gridlines. */
  showGridlines?: boolean;
  /** Whether numeric zeros are displayed. Absent means true. */
  showZeros?: boolean;
  /** Normal-view zoom percentage, integer 10–400. Absent means 100. */
  zoom?: number;
  /** Normalized worksheet tab color. Legacy documents without this field have no color. */
  tabColor?: string;
  /** Visible grid dimensions for this worksheet. Legacy documents fall back to workbook config. */
  gridRows?: number;
  gridCols?: number;
  cells: Record<string, CellData>;
  borderEdges: Record<string, BorderEdge>;
  merges: Record<string, MergeRegion>;
  rowFormats?: AxisFormatRun[];
  columnFormats?: AxisFormatRun[];
  columnWidths: Record<number, number>;
  /** Default row height in pixels; absence uses the application standard. */
  defaultRowHeight?: number;
  rowHeights: Record<number, number>;
  /**
   * Manual row/column hide state. Filter-hidden snapshots belong to filter
   * regions and are exposed as the derived `filteredRows` union
   * so filters can be cleared without un-hiding manually hidden rows.
   */
  hiddenColumns?: Record<number, boolean>;
  hiddenRows?: Record<number, boolean>;
  filteredRows?: Record<number, boolean>;
  /** Durable row outline groups. Legacy documents have no groups. */
  rowGroups?: WorksheetOutlineGroup[];
  /** Durable column outline groups. Legacy documents have no groups. */
  columnGroups?: WorksheetOutlineGroup[];
  frozenRows?: number;
  frozenColumns?: number;
  filters?: WorksheetFilter;
  conditionalFormats?: ConditionalFormatRule[];
  dataValidationRules?: DataValidationRule[];
  printSettings?: WorksheetPrintSettings;
  protection?: WorksheetProtection;
}

export interface SelectionRange {
  start: CellCoord;
  end: CellCoord;
  whole?: "rows" | "columns" | "sheet";
}

export interface SelectionState {
  activeCell: CellCoord;
  ranges: SelectionRange[];
}
