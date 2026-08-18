import type { XlsxCompatibilityWarning } from "./xlsx-workbook";

export type XlsxCoreDateSystem = "1900" | "1904";
export type XlsxCoreCalculationMode = "automatic" | "automatic-except-tables" | "manual";
export type XlsxCoreSheetVisibility = "visible" | "hidden" | "very-hidden";

export type XlsxCoreCellValue =
  | { readonly kind: "string"; readonly value: string; readonly richText?: boolean }
  | { readonly kind: "number"; readonly value: number }
  | { readonly kind: "boolean"; readonly value: boolean }
  | { readonly kind: "date"; readonly value: string }
  | { readonly kind: "error"; readonly value: string };

export type XlsxCoreFormulaKind = "ordinary" | "shared" | "array" | "data-table";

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
}

export interface XlsxCoreMergeRecord {
  readonly start: { readonly row: number; readonly col: number };
  readonly end: { readonly row: number; readonly col: number };
}

export interface XlsxCoreWorksheetRecord {
  readonly name: string;
  readonly visibility: XlsxCoreSheetVisibility;
  readonly showGridlines: boolean;
  readonly frozenRows: number;
  readonly frozenColumns: number;
  readonly cells: readonly XlsxCoreCellRecord[];
  readonly merges: readonly XlsxCoreMergeRecord[];
}

export interface XlsxCoreWorkbookRecord {
  readonly dateSystem: XlsxCoreDateSystem;
  readonly calculationMode: XlsxCoreCalculationMode;
  readonly fullCalculationOnLoad: boolean;
  readonly sheets: readonly XlsxCoreWorksheetRecord[];
}

export interface DecodedXlsxCoreWorkbook {
  readonly workbook: XlsxCoreWorkbookRecord;
  readonly warnings: readonly XlsxCompatibilityWarning[];
}
