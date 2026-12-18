import type {ColorSpec, ColorTheme} from "@msheet/color";
import type { XlsxCompatibilityWarning } from "./xlsx-workbook";

export type XlsxCoreDateSystem = "1900" | "1904";
export type XlsxCoreCalculationMode = "automatic" | "automatic-except-tables" | "manual";
export type XlsxCoreSheetVisibility = "visible" | "hidden" | "very-hidden";

export const XLSX_DEFAULT_FONT_FAMILY = "Calibri";
export const XLSX_DEFAULT_FONT_SIZE = 11;

export interface XlsxCoreTextRunFontRecord {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly strikethrough?: boolean;
  readonly underline?: "single" | "double" | "singleAccounting" | "doubleAccounting" | "none";
  readonly vertAlign?: "superscript" | "subscript" | "baseline";
  readonly size?: number;
  readonly family?: string;
  readonly color?: ColorSpec;
  readonly outline?: boolean;
  readonly shadow?: boolean;
  readonly condense?: boolean;
  readonly extend?: boolean;
}
export interface XlsxCoreTextRun {
  readonly text: string;
  readonly font?: XlsxCoreTextRunFontRecord;
}

export type XlsxCoreCellValue =
  | { readonly kind: "string"; readonly value: string; readonly runs?: readonly XlsxCoreTextRun[] }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "date"; readonly value: string }
  | { readonly kind: "error"; readonly value: string };

export type XlsxCoreFormulaKind =
  | "ordinary"
  | "shared"
  | "array"
  | "dynamic-array"
  | "data-table";

export interface XlsxCoreFormulaRecord {
  readonly kind: XlsxCoreFormulaKind;
  readonly expression: string | null;
  readonly reference?: string;
  readonly sharedIndex?: number;
}

export interface XlsxCoreCellRecord {
  readonly row: number;
  readonly col: number;
  readonly value?: XlsxCoreCellValue;
  readonly formula?: XlsxCoreFormulaRecord;
  readonly styleIndex?: number;
  /** Writer storage hint for literal strings; imports normalize either representation. */
  readonly stringStorage?: "inline";
}

export interface XlsxCoreMergeRecord {
  readonly start: { readonly row: number; readonly col: number };
  readonly end: { readonly row: number; readonly col: number };
}

export interface XlsxCoreFontRecord {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
  readonly family?: string;
  readonly size?: number;
  readonly color?: ColorSpec;
}

export interface XlsxCoreAlignmentRecord {
  readonly horizontal?: "left" | "center" | "right" | "centerContinuous";
  readonly vertical?: "top" | "middle" | "bottom";
  readonly wrapText?: boolean;
  readonly indent?: number;
}

export interface XlsxCoreBorderSideRecord {
  readonly style: string;
  readonly color?: ColorSpec;
}

export interface XlsxCoreBorderRecord {
  readonly top?: XlsxCoreBorderSideRecord;
  readonly right?: XlsxCoreBorderSideRecord;
  readonly bottom?: XlsxCoreBorderSideRecord;
  readonly left?: XlsxCoreBorderSideRecord;
}

export interface XlsxCoreStyleRecord {
  readonly numberFormat?: string;
  /** Identity of a format resolved from Excel's built-in table, not a custom numFmt. */
  readonly numberFormatId?: number;
  readonly font?: XlsxCoreFontRecord;
  readonly fillColor?: ColorSpec;
  readonly alignment?: XlsxCoreAlignmentRecord;
  readonly border?: XlsxCoreBorderRecord;
  readonly protection?: {
    readonly locked: boolean;
    readonly hiddenFormula: boolean;
  };
}

/** DXFs used for fixed filters and conditional formatting have concrete colors. */
export type XlsxCoreConcreteStyleRecord = Omit<XlsxCoreStyleRecord, "font" | "fillColor" | "border"> & {
  readonly font?: Omit<XlsxCoreFontRecord, "color"> & {readonly color?: string};
  readonly fillColor?: string;
  readonly border?: {readonly [K in keyof XlsxCoreBorderRecord]?: Omit<XlsxCoreBorderSideRecord, "color"> & {readonly color?: string}};
};
export interface XlsxCoreCustomTableStyleRecord {
  readonly name: string;
  readonly pivot: boolean;
  readonly table: boolean;
  readonly elements: readonly {readonly type: string; readonly differentialStyleIndex?: number; readonly size?: number}[];
}

/** A formula operand stored without the leading `=` used by the supported model formulas. */
export interface XlsxCoreConditionalFormatFormulaOperand {
  readonly kind: "formula";
  readonly expression: string;
}

export type XlsxCoreConditionalFormatOperand =
  | number
  | XlsxCoreConditionalFormatFormulaOperand;

export type XlsxCoreConditionalFormatStop =
  | { readonly type: "min" }
  | { readonly type: "mid" }
  | { readonly type: "max" }
  | { readonly type: "number"; readonly value: number }
  | { readonly type: "percent"; readonly value: number }
  | { readonly type: "percentile"; readonly value: number }
  | { readonly type: "formula"; readonly expression: string };

export type XlsxCoreConditionalFormatIconSetId =
  | "3Arrows"
  | "3ArrowsGray"
  | "3TrafficLights1"
  | "3TrafficLights2";

export type XlsxCoreConditionalFormatIconSetThreshold =
  | { readonly type: "number"; readonly value: XlsxCoreConditionalFormatOperand; readonly inclusive: boolean }
  | { readonly type: "percent"; readonly value: XlsxCoreConditionalFormatOperand; readonly inclusive: boolean }
  | { readonly type: "percentile"; readonly value: XlsxCoreConditionalFormatOperand; readonly inclusive: boolean }
  | { readonly type: "formula"; readonly expression: string; readonly inclusive: boolean };

export type XlsxCoreConditionalFormatCondition =
  | {
      readonly type: "cellValue";
      readonly operator:
        | "greaterThan"
        | "greaterThanOrEqual"
        | "lessThan"
        | "lessThanOrEqual"
        | "equalTo"
        | "notEqualTo";
      readonly value: XlsxCoreConditionalFormatOperand;
    }
  | {
      readonly type: "cellValue";
      readonly operator: "between" | "notBetween";
      readonly value: XlsxCoreConditionalFormatOperand;
      readonly value2: XlsxCoreConditionalFormatOperand;
    }
  | {
      readonly type: "formula";
      readonly expression: string;
    }
  | {
      readonly type: "text";
      readonly operator: "contains" | "notContains" | "beginsWith" | "endsWith" | "equalTo";
      readonly value: string | XlsxCoreConditionalFormatFormulaOperand;
    }
  | {
      readonly type: "blank";
      readonly operator: "blank" | "nonBlank";
    }
  | {
      readonly type: "error";
      readonly operator: "error" | "nonError";
    }
  | {
      readonly type: "duplicateValues";
      readonly operator: "duplicate" | "unique";
    }
  | {
      readonly type: "rankedValues";
      readonly direction: "top" | "bottom";
      readonly mode: "count" | "percent";
      readonly value: number;
    }
  | {
      readonly type: "averageValues";
      readonly operator:
        | "aboveAverage"
        | "belowAverage"
        | "atOrAboveAverage"
        | "atOrBelowAverage";
    }
  | {
      readonly type: "relativeDate";
      readonly operator:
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
    }
  | {
      readonly type: "date";
      readonly operator:
        | "dateIs"
        | "dateBefore"
        | "dateOnOrBefore"
        | "dateAfter"
        | "dateOnOrAfter";
      readonly value: XlsxCoreConditionalFormatOperand;
    }
  | {
      readonly type: "colorScale";
      readonly minColor: string;
      readonly min: XlsxCoreConditionalFormatStop;
      readonly midColor?: string;
      readonly mid?: XlsxCoreConditionalFormatStop;
      readonly maxColor: string;
      readonly max: XlsxCoreConditionalFormatStop;
    }
  | {
      readonly type: "dataBar";
      readonly color: string;
      /** x14 data-bar colors are emitted and imported as a linked pair. */
      readonly negativeColor?: string;
      readonly axisColor?: string;
      readonly min: Exclude<XlsxCoreConditionalFormatStop, { readonly type: "mid" }>;
      readonly max: Exclude<XlsxCoreConditionalFormatStop, { readonly type: "mid" }>;
      readonly showValue: boolean;
    }
  | {
      readonly type: "iconSet";
      readonly iconSet: XlsxCoreConditionalFormatIconSetId;
      readonly thresholds: readonly [
        XlsxCoreConditionalFormatIconSetThreshold,
        XlsxCoreConditionalFormatIconSetThreshold,
      ];
      readonly reverse: boolean;
      readonly showValue: boolean;
    };

export interface XlsxCoreConditionalFormatRuleRecord {
  readonly ranges: readonly XlsxCoreMergeRecord[];
  /** Positive SpreadsheetML evaluation priority. */
  readonly priority: number;
  readonly stopIfTrue: boolean;
  readonly differentialStyleIndex?: number;
  readonly condition: XlsxCoreConditionalFormatCondition;
}

export type XlsxCoreDataValidationType =
  | "whole"
  | "decimal"
  | "list"
  | "date"
  | "time"
  | "textLength"
  | "custom";

export type XlsxCoreDataValidationOperator =
  | "between"
  | "notBetween"
  | "equal"
  | "notEqual"
  | "lessThan"
  | "lessThanOrEqual"
  | "greaterThan"
  | "greaterThanOrEqual";

export type XlsxCoreDataValidationErrorStyle =
  | "stop"
  | "warning"
  | "information";

export interface XlsxCoreDataValidationRecord {
  readonly ranges: readonly XlsxCoreMergeRecord[];
  /** The source schema family. x14 is required for some cross-sheet list formulas. */
  readonly dialect: "standard" | "x14";
  readonly type: XlsxCoreDataValidationType;
  readonly operator?: XlsxCoreDataValidationOperator;
  /** SpreadsheetML formula text without a leading `=`. */
  readonly formula1?: string;
  /** SpreadsheetML formula text without a leading `=`. */
  readonly formula2?: string;
  readonly allowBlank: boolean;
  /** SpreadsheetML's inverted flag: true suppresses the list dropdown. */
  readonly showDropDown: boolean;
  readonly showInputMessage: boolean;
  readonly showErrorMessage: boolean;
  readonly errorStyle: XlsxCoreDataValidationErrorStyle;
  readonly promptTitle?: string;
  readonly prompt?: string;
  readonly errorTitle?: string;
  readonly error?: string;
}

export interface XlsxCoreHyperlinkRecord {
  readonly range: XlsxCoreMergeRecord;
  /** External relationship target. Omitted for links within this workbook. */
  readonly externalTarget?: string;
  /** Location in this workbook or within an external target. */
  readonly location?: string;
  readonly tooltip?: string;
  readonly display?: string;
}

export interface XlsxCoreNoteRecord {
  readonly row: number;
  readonly col: number;
  readonly author: string;
  /** Plain concatenated SpreadsheetML comment text. */
  readonly text: string;
}

export interface XlsxCoreCommentPersonRecord {
  readonly id: string;
  readonly displayName: string;
  readonly userId?: string;
  readonly providerId?: string;
}

export interface XlsxCoreThreadedCommentMentionRecord {
  readonly id: string;
  readonly personId: string;
  readonly startIndex: number;
  readonly length: number;
}

export interface XlsxCoreThreadedCommentRecord {
  readonly row: number;
  readonly col: number;
  readonly id: string;
  readonly parentId?: string;
  readonly personId: string;
  readonly createdAt: string;
  readonly text: string;
  readonly done?: boolean;
  readonly mentions?: readonly XlsxCoreThreadedCommentMentionRecord[];
}

export type XlsxCoreChartType =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  | "bubble";

export interface XlsxCoreChartRangeReferenceRecord {
  readonly sheetIndex: number;
  readonly range: XlsxCoreMergeRecord;
}

export interface XlsxCoreChartCellReferenceRecord {
  readonly sheetIndex: number;
  readonly row: number;
  readonly col: number;
}

export interface XlsxCoreChartFillStyleRecord {
  readonly color?: string;
  readonly transparency?: number;
}

export interface XlsxCoreChartLineStyleRecord {
  readonly color?: string;
  readonly transparency?: number;
  readonly width?: number;
  readonly dash?: "solid" | "dash" | "dot" | "dashDot" | "longDash";
}

export interface XlsxCoreChartMarkerStyleRecord {
  readonly shape?:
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
  readonly size?: number;
  readonly fill?: XlsxCoreChartFillStyleRecord;
  readonly line?: XlsxCoreChartLineStyleRecord;
}

export interface XlsxCoreChartSeriesStyleRecord {
  readonly color?: string;
  readonly fill?: XlsxCoreChartFillStyleRecord;
  readonly line?: XlsxCoreChartLineStyleRecord;
  readonly marker?: XlsxCoreChartMarkerStyleRecord;
}

export interface XlsxCoreChartTextStyleRecord {
  readonly bold?: boolean;
  readonly color?: string;
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly italic?: boolean;
}

export interface XlsxCoreChartTextRecord {
  readonly text?: string;
  readonly source?: XlsxCoreChartCellReferenceRecord;
  readonly style?: XlsxCoreChartTextStyleRecord;
}

export interface XlsxCoreChartGridlineStyleRecord {
  readonly line?: XlsxCoreChartLineStyleRecord;
}

export interface XlsxCoreChartAxisRecord {
  readonly axisType?: "auto" | "category" | "date" | "value";
  readonly crossesAt?: "auto" | "maximum" | "minimum" | "zero" | number;
  readonly labelRotation?: number;
  readonly logarithmic?: boolean;
  readonly logBase?: number;
  readonly majorGridlines?: XlsxCoreChartGridlineStyleRecord;
  readonly majorUnit?: number;
  readonly maximum?: number;
  readonly minimum?: number;
  readonly minorGridlines?: XlsxCoreChartGridlineStyleRecord;
  readonly minorUnit?: number;
  readonly numberFormat?: string;
  readonly position?: "bottom" | "left" | "right" | "top";
  readonly reverse?: boolean;
  readonly title?: XlsxCoreChartTextRecord;
}

export interface XlsxCoreChartAreaStyleRecord {
  readonly fill?: XlsxCoreChartFillStyleRecord;
  readonly line?: XlsxCoreChartLineStyleRecord;
}

export interface XlsxCoreChartSeriesRecord {
  readonly axisGroup?: "primary" | "secondary";
  readonly chartType?: XlsxCoreChartType;
  readonly name?: string;
  readonly nameSource?: XlsxCoreChartCellReferenceRecord;
  readonly categorySource?: XlsxCoreChartRangeReferenceRecord;
  readonly valuesSource: XlsxCoreChartRangeReferenceRecord;
  readonly xValuesSource?: XlsxCoreChartRangeReferenceRecord;
  readonly bubbleSizeSource?: XlsxCoreChartRangeReferenceRecord;
  readonly style?: XlsxCoreChartSeriesStyleRecord;
}

export interface XlsxCoreChartRecord {
  readonly name: string;
  readonly zIndex: number;
  readonly anchor: {
    readonly row: number;
    readonly col: number;
    readonly offsetX: number;
    readonly offsetY: number;
    readonly width: number;
    readonly height: number;
  };
  readonly type: XlsxCoreChartType;
  readonly source?: XlsxCoreChartRangeReferenceRecord & {
    readonly orientation: "columns" | "rows";
  };
  /**
   * Package-neutral PivotChart binding. The worksheet/name pair identifies
   * the source PivotTable; chart series formulas remain a display snapshot.
   */
  readonly pivotSource?: {
    readonly sheetIndex?: number;
    readonly pivotTableName: string;
    readonly formatId: number;
  };
  readonly series: readonly XlsxCoreChartSeriesRecord[];
  readonly title?: string;
  readonly titleSource?: XlsxCoreChartCellReferenceRecord;
  readonly titleOverlay?: boolean;
  readonly titleStyle?: XlsxCoreChartTextStyleRecord;
  readonly showTitle: boolean;
  readonly showLegend: boolean;
  readonly legendPosition?: "bottom" | "left" | "right" | "top" | "topRight";
  readonly legendOverlay?: boolean;
  readonly legendStyle?: XlsxCoreChartTextStyleRecord;
  readonly showCategoryAxis: boolean;
  readonly showValueAxis: boolean;
  readonly showGridlines: boolean;
  readonly dataLabels?: {
    readonly position?:
      | "bestFit"
      | "center"
      | "insideBase"
      | "insideEnd"
      | "outsideEnd";
    readonly showCategoryName?: boolean;
    readonly showLegendKey?: boolean;
    readonly showPercentage?: boolean;
    readonly showSeriesName?: boolean;
    readonly showValue?: boolean;
    readonly numberFormat?: string;
    readonly separator?: string;
    readonly style?: XlsxCoreChartTextStyleRecord;
  };
  readonly axes?: {
    readonly primaryCategory?: XlsxCoreChartAxisRecord;
    readonly primaryValue?: XlsxCoreChartAxisRecord;
    readonly secondaryCategory?: XlsxCoreChartAxisRecord;
    readonly secondaryValue?: XlsxCoreChartAxisRecord;
  };
  readonly categoryStyles?: readonly XlsxCoreChartSeriesStyleRecord[];
  readonly chartAreaStyle?: XlsxCoreChartAreaStyleRecord;
  readonly plotAreaStyle?: XlsxCoreChartAreaStyleRecord;
  readonly blankCellMode?: "gap" | "zero" | "connect";
  readonly includeHiddenRows?: boolean;
}

export type XlsxCoreImageContentType = "image/png" | "image/jpeg" | "image/gif";

export interface XlsxCoreImageRecord {
  readonly name: string;
  readonly zIndex: number;
  readonly anchor: {
    readonly row: number;
    readonly col: number;
    readonly offsetX: number;
    readonly offsetY: number;
    readonly width: number;
    readonly height: number;
  };
  readonly contentType: XlsxCoreImageContentType;
  readonly data: Uint8Array;
  readonly description?: string;
  readonly title?: string;
}

export type XlsxCorePrintPaperSize =
  | {
      readonly kind: "preset";
      readonly id: "letter" | "legal" | "tabloid" | "a3" | "a4" | "a5";
    }
  | {
      readonly kind: "custom";
      readonly widthMm: number;
      readonly heightMm: number;
    };

export type XlsxCorePrintMargins =
  | {
      readonly kind: "preset";
      readonly id: "normal" | "narrow" | "wide";
    }
  | {
      readonly kind: "custom";
      readonly topMm: number;
      readonly rightMm: number;
      readonly bottomMm: number;
      readonly leftMm: number;
    };

export type XlsxCorePrintScaling =
  | { readonly kind: "actual" }
  | { readonly kind: "percentage"; readonly percentage: number }
  | { readonly kind: "fit-width" }
  | { readonly kind: "fit-height" }
  | { readonly kind: "fit-page" };

export interface XlsxCorePrintTitleRange {
  readonly start: number;
  readonly end: number;
}

export type XlsxCoreHeaderFooterField =
  | { readonly kind: "text"; readonly text: string }
  | { readonly kind: "page-number" }
  | { readonly kind: "page-count" }
  | { readonly kind: "workbook-name" }
  | { readonly kind: "sheet-name" }
  | { readonly kind: "date" }
  | { readonly kind: "time" };

export interface XlsxCoreHeaderFooterSections {
  readonly left?: XlsxCoreHeaderFooterField;
  readonly center?: XlsxCoreHeaderFooterField;
  readonly right?: XlsxCoreHeaderFooterField;
}

export interface XlsxCoreHeaderFooter {
  readonly header?: XlsxCoreHeaderFooterSections;
  readonly footer?: XlsxCoreHeaderFooterSections;
}

/** Format-native worksheet print semantics without an application-model dependency. */
export interface XlsxCorePrintSettingsRecord {
  readonly orientation: "portrait" | "landscape";
  readonly paperSize: XlsxCorePrintPaperSize;
  readonly margins: XlsxCorePrintMargins;
  readonly scaling: XlsxCorePrintScaling;
  readonly printGridlines: boolean;
  readonly printHeadings: boolean;
  readonly printArea?: readonly XlsxCoreMergeRecord[];
  readonly manualRowBreaks?: readonly number[];
  readonly manualColumnBreaks?: readonly number[];
  readonly repeatRows?: XlsxCorePrintTitleRange;
  readonly repeatColumns?: XlsxCorePrintTitleRange;
  readonly headerFooter?: XlsxCoreHeaderFooter;
}

export interface XlsxCoreProtectionPermissions {
  readonly selectLockedCells: boolean;
  readonly selectUnlockedCells: boolean;
  readonly formatCells: boolean;
  readonly formatColumns: boolean;
  readonly formatRows: boolean;
  readonly insertColumns: boolean;
  readonly insertRows: boolean;
  readonly insertHyperlinks: boolean;
  readonly deleteColumns: boolean;
  readonly deleteRows: boolean;
  readonly sort: boolean;
  readonly autoFilter: boolean;
  readonly pivotTables: boolean;
  readonly editObjects: boolean;
  readonly editScenarios: boolean;
}

export type XlsxCoreProtectionVerifier =
  | { readonly kind: "legacy"; readonly hash: string }
  | {
      readonly kind: "modern";
      readonly algorithm: string;
      readonly hashValue: string;
      readonly saltValue: string;
      readonly spinCount: number;
    };

export type XlsxCoreEditableRangeAccess =
  | { readonly kind: "open" }
  | { readonly kind: "password"; readonly verifier: XlsxCoreProtectionVerifier };

export interface XlsxCoreEditableRange {
  readonly name: string;
  readonly ranges: readonly XlsxCoreMergeRecord[];
  readonly access: XlsxCoreEditableRangeAccess;
}

/** Format-native worksheet protection metadata; it never represents encryption. */
export interface XlsxCoreProtectionRecord {
  readonly permissions: XlsxCoreProtectionPermissions;
  readonly verifier?: XlsxCoreProtectionVerifier;
  readonly editableRanges?: readonly XlsxCoreEditableRange[];
}

export interface XlsxCoreColumnDimensionRecord {
  readonly styleIndex?: number;
  readonly min: number;
  readonly max: number;
  readonly width?: number;
  readonly hidden?: boolean;
  /** SpreadsheetML outline depth. Excel supports levels 0 through 7. */
  readonly outlineLevel?: number;
  /** Marks the summary column for a collapsed outline group. */
  readonly collapsed?: boolean;
}

export interface XlsxCoreRowDimensionRecord {
  /** Present only when the source row enables customFormat. */
  readonly styleIndex?: number;
  readonly index: number;
  readonly height?: number;
  readonly hidden?: boolean;
  /** SpreadsheetML outline depth. Excel supports levels 0 through 7. */
  readonly outlineLevel?: number;
  /** Marks the summary row for a collapsed outline group. */
  readonly collapsed?: boolean;
}

export type XlsxCoreCustomFilterOperator =
  | "equal"
  | "notEqual"
  | "greaterThan"
  | "greaterThanOrEqual"
  | "lessThan"
  | "lessThanOrEqual";

export interface XlsxCoreCustomFilterRecord {
  readonly operator: XlsxCoreCustomFilterOperator;
  readonly value: string;
}

export interface XlsxCoreFilterDateGroupRecord {
  readonly grouping: "year" | "month" | "day" | "hour" | "minute" | "second";
  readonly year: number;
  readonly month?: number;
  readonly day?: number;
  readonly hour?: number;
  readonly minute?: number;
  readonly second?: number;
}

export type XlsxCoreFilterCriterionRecord =
  | {
      readonly kind: "values";
      readonly values: readonly string[];
      readonly dateGroups?: readonly XlsxCoreFilterDateGroupRecord[];
      readonly includeBlank: boolean;
    }
  | {
      readonly kind: "custom";
      readonly join: "and" | "or";
      readonly criteria: readonly XlsxCoreCustomFilterRecord[];
    }
  | {
      readonly kind: "color";
      readonly target: "fill" | "font";
      readonly differentialStyleIndex: number;
    };

export interface XlsxCoreFilterColumnRecord {
  /** Absolute zero-based worksheet column index. */
  readonly col: number;
  readonly criterion: XlsxCoreFilterCriterionRecord;
}

export type XlsxCoreFilterSortRecord =
  | {
      readonly kind: "value";
      readonly col: number;
      readonly order: "asc" | "desc";
    }
  | {
      readonly kind: "color";
      readonly col: number;
      readonly target: "fill" | "font";
      readonly differentialStyleIndex: number;
    };

export type XlsxCoreUnsupportedFilterKind = "dynamic" | "top10" | "icon" | "dateGroup" | "calendar" | "extraComparisons" | "multipleCriteria" | "extension";

export interface XlsxCoreAutoFilterRecord {
  readonly range: XlsxCoreMergeRecord;
  readonly columns: readonly XlsxCoreFilterColumnRecord[];
  /** Columns read incompletely; never also present as clean entries in columns. */
  readonly unsupportedColumns?: readonly {readonly col: number; readonly kinds: readonly XlsxCoreUnsupportedFilterKind[]}[];
  readonly sort?: XlsxCoreFilterSortRecord;
}

export type XlsxCoreTableTotalFunction =
  | "none"
  | "sum"
  | "average"
  | "count"
  | "countNums"
  | "min"
  | "max"
  | "stdDev"
  | "var"
  | "custom";

export interface XlsxCoreTableColumnRecord {
  readonly id: number;
  readonly name: string;
  readonly calculatedFormula?: string;
  readonly totalFunction?: XlsxCoreTableTotalFunction;
  readonly totalFormula?: string;
}

export interface XlsxCoreTableStyleRecord {
  readonly name?: string;
  readonly firstColumn: boolean;
  readonly lastColumn: boolean;
  readonly bandedRows: boolean;
  readonly bandedColumns: boolean;
}

export interface XlsxCoreTableRecord {
  /** Non-zero workbook-unique SpreadsheetML table id. */
  readonly id: number;
  readonly name: string;
  readonly range: XlsxCoreMergeRecord;
  readonly hasHeaders: boolean;
  readonly showTotals: boolean;
  /** False may coexist with an active autoFilter: every column button is hidden. */
  readonly showFilterButtons: boolean;
  readonly autoFilter?: XlsxCoreAutoFilterRecord;
  readonly columns: readonly XlsxCoreTableColumnRecord[];
  readonly style: XlsxCoreTableStyleRecord;
}

export type XlsxCorePivotCacheSourceRecord =
  | {
      readonly kind: "range";
      readonly sheetIndex: number;
      readonly range: XlsxCoreMergeRecord;
    }
  | {
      readonly kind: "table";
      readonly tableName: string;
    };

export interface XlsxCorePivotSharedItemRecord {
  /** Missing means the PivotCache's semantic blank member. */
  readonly value?: XlsxCoreCellValue;
}

export interface XlsxCorePivotCacheFieldGroupRecord {
  /** Zero-based cache-field index that supplies the ungrouped values. */
  readonly baseFieldIndex?: number;
  /** Optional zero-based parent grouping field in an OOXML grouping hierarchy. */
  readonly parentFieldIndex?: number;
  readonly range?: {
    readonly groupBy: "range" | "days" | "months" | "quarters" | "years";
    readonly autoStart: boolean;
    readonly autoEnd: boolean;
    readonly startNumber?: number;
    readonly endNumber?: number;
    readonly startDate?: string;
    readonly endDate?: string;
    readonly interval?: number;
  };
  /** One group-item index per shared item in the base field. */
  readonly discreteItemIndexes?: readonly number[];
  readonly groupItems: readonly XlsxCorePivotSharedItemRecord[];
}

export interface XlsxCorePivotCacheFieldRecord {
  readonly name: string;
  /** Defaults to true. False identifies an application-created grouping field. */
  readonly databaseField?: boolean;
  readonly sharedItems: readonly XlsxCorePivotSharedItemRecord[];
  readonly grouping?: XlsxCorePivotCacheFieldGroupRecord;
}

export interface XlsxCorePivotCacheRecord {
  readonly cacheId: number;
  readonly source?: XlsxCorePivotCacheSourceRecord;
  readonly fields: readonly XlsxCorePivotCacheFieldRecord[];
  readonly refreshOnLoad: boolean;
  /** Retained source snapshot, distinct from current worksheet values. Consumers
   * decide whether to retain it or refresh from the source. Absence means no records part. */
  readonly records?: readonly (readonly (XlsxCoreCellValue | undefined)[])[];
}

export type XlsxCorePivotFilterRecord =
  | {
      readonly kind: "report" | "axis";
      readonly fieldIndex: number;
      readonly mode: "include" | "exclude";
      readonly sharedItemIndexes: readonly number[];
    }
  | {
      readonly kind: "label";
      readonly fieldIndex: number;
      readonly operator:
        | "equals"
        | "notEquals"
        | "beginsWith"
        | "endsWith"
        | "contains"
        | "doesNotContain";
      readonly value: string;
    }
  | {
      readonly kind: "value";
      readonly fieldIndex: number;
      /** Zero-based index into the PivotTable's dataFields collection. */
      readonly measureIndex: number;
      readonly operator:
        | "equals"
        | "notEquals"
        | "greaterThan"
        | "greaterThanOrEqual"
        | "lessThan"
        | "lessThanOrEqual"
        | "between"
        | "notBetween";
      readonly value: number;
      readonly secondValue?: number;
    }
  | {
      readonly kind: "rank";
      readonly fieldIndex: number;
      /** Zero-based index into the PivotTable's dataFields collection. */
      readonly measureIndex: number;
      readonly direction: "top" | "bottom";
      readonly count: number;
    };

export interface XlsxCorePivotDataFieldRecord {
  readonly fieldIndex: number;
  readonly name: string;
  readonly aggregation: "sum" | "count" | "countNumbers" | "average" | "min" | "max";
  readonly displayFormat?: string;
  readonly numberFormatId?: number;
  readonly valueCalculation?:
    | "normal"
    | "percentOfGrandTotal"
    | "percentOfRowTotal"
    | "percentOfColumnTotal";
}

export interface XlsxCorePivotTableRecord {
  readonly name: string;
  readonly cacheId: number;
  readonly fieldCount: number;
  readonly dataFieldCount: number;
  readonly unsupportedSemantics?: true;
  /** Complete materialized PivotTable output range in its destination worksheet. */
  readonly location: XlsxCoreMergeRecord;
  readonly rowFieldIndexes: readonly number[];
  readonly columnFieldIndexes: readonly number[];
  readonly reportFieldIndexes: readonly number[];
  readonly filters: readonly XlsxCorePivotFilterRecord[];
  readonly dataFields: readonly XlsxCorePivotDataFieldRecord[];
  readonly grandTotalMode: "rowsAndColumns" | "rowsOnly" | "columnsOnly" | "off";
  readonly subtotalFieldIndexes: readonly number[];
  readonly reportLayout: "compact" | "outline" | "tabular";
  readonly showItemsWithNoDataFieldIndexes: readonly number[];
  readonly sort: readonly {
    readonly fieldIndex: number;
    readonly direction: "ascending" | "descending";
    readonly by:
      | { readonly kind: "label" }
      | {
          readonly kind: "value";
          /** Zero-based index into the PivotTable's dataFields collection. */
          readonly measureIndex: number;
        };
  }[];
  readonly style: {
    readonly styleId: "none" | "lightGreen" | "mediumGreen";
    /** Raw source/explicit export name; custom definitions are interpreted by consumers. */
    readonly name?: string;
    readonly showRowHeaders: boolean;
    readonly showColumnHeaders: boolean;
    readonly bandedRows: boolean;
    readonly bandedColumns: boolean;
  };
}

export interface XlsxCoreWorksheetRecord {
  readonly name: string;
  readonly visibility: XlsxCoreSheetVisibility;
  readonly tabColor?: string;
  /** Stored sheetFormatPr height in points, independent of customHeight. */
  readonly defaultRowHeight?: number;
  /** Stored sheetFormatPr flag; omitted when unspecified. */
  readonly customHeight?: boolean;
  readonly zeroHeight?: boolean;
  readonly showGridlines: boolean;
  readonly showZeros?: boolean;
  /** Raw attributes of the selected sheetView, without zoom policy or validation. */
  readonly zoomScale?: string;
  readonly zoomScaleNormal?: string;
  readonly view?: string;
  readonly frozenRows: number;
  readonly frozenColumns: number;
  readonly columns: readonly XlsxCoreColumnDimensionRecord[];
  readonly rows: readonly XlsxCoreRowDimensionRecord[];
  readonly cells: readonly XlsxCoreCellRecord[];
  readonly merges: readonly XlsxCoreMergeRecord[];
  readonly autoFilter?: XlsxCoreAutoFilterRecord;
  readonly tables?: readonly XlsxCoreTableRecord[];
  readonly conditionalFormats?: readonly XlsxCoreConditionalFormatRuleRecord[];
  readonly dataValidations?: readonly XlsxCoreDataValidationRecord[];
  readonly hyperlinks?: readonly XlsxCoreHyperlinkRecord[];
  readonly notes?: readonly XlsxCoreNoteRecord[];
  readonly threadedComments?: readonly XlsxCoreThreadedCommentRecord[];
  readonly charts?: readonly XlsxCoreChartRecord[];
  readonly images?: readonly XlsxCoreImageRecord[];
  readonly pivotTables?: readonly XlsxCorePivotTableRecord[];
  readonly printSettings?: XlsxCorePrintSettingsRecord;
  readonly protection?: XlsxCoreProtectionRecord;
}

/** A workbook-defined name expression, stored without the leading `=` used by the supported model formulas. */
export interface XlsxCoreDefinedNameRecord {
  readonly name: string;
  readonly expression: string;
  /** Zero-based workbook sheet index when the name is worksheet-local. */
  readonly localSheetIndex?: number;
  readonly hidden?: boolean;
  readonly comment?: string;
}

export interface XlsxCoreWorkbookRecord {
  readonly dateSystem: XlsxCoreDateSystem;
  readonly calculationMode: XlsxCoreCalculationMode;
  readonly fullCalculationOnLoad: boolean;
  /** Workbook-level most-recently-used custom colors, normalized as RGB hex. */
  readonly customColors?: readonly string[];
  readonly colorTheme?: ColorTheme;
  readonly defaultFont?: XlsxCoreFontRecord;
  readonly defaultFontColor?: ColorSpec;
  readonly customTableStyles?: readonly XlsxCoreCustomTableStyleRecord[];
  readonly commentPersons?: readonly XlsxCoreCommentPersonRecord[];
  readonly styles: readonly XlsxCoreStyleRecord[];
  readonly differentialStyles?: readonly XlsxCoreConcreteStyleRecord[];
  readonly sheets: readonly XlsxCoreWorksheetRecord[];
  readonly definedNames?: readonly XlsxCoreDefinedNameRecord[];
  readonly pivotCaches?: readonly XlsxCorePivotCacheRecord[];
}

export interface DecodedXlsxCoreWorkbook {
  /** Resolved source font selected by each cell XF, including font 0 and empty
   * fonts. Absent boolean properties are raw absences, not inherited values.
   * Read-only provenance, indexed exactly like workbook.styles. */
  readonly styleFonts?: readonly XlsxCoreFontRecord[];
  readonly workbook: XlsxCoreWorkbookRecord;
  readonly warnings: readonly XlsxCompatibilityWarning[];
  /** Read-only source provenance: XFs selecting a nonzero font whose source
   * color is absent or automatic. Not part of the writable workbook model. */
  // Must stay a subset of workbook.styles indexes, never a separate style table.
  readonly automaticFontStyleIndexes?: readonly number[];
}
