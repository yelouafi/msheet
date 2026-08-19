import type { PersistedState } from "./SpreadsheetEngine";

export const XLSX_WORKBOOK_EXTENSION = ".xlsx";
export const XLSX_WORKBOOK_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export type XlsxWorkbookFormatErrorCode =
  | "empty-workbook"
  | "file-too-large"
  | "invalid-file";

export class XlsxWorkbookFormatError extends Error {
  constructor(
    public readonly code: XlsxWorkbookFormatErrorCode,
    message: string,
  ) {
    super(message);
    this.name = "XlsxWorkbookFormatError";
  }
}

export type XlsxCompatibilityWarningCode =
  | "charts"
  | "conditional-formats"
  | "custom-colors"
  | "data-validation"
  | "dimensions-approximated"
  | "external-links"
  | "formula-result"
  | "hyperlinks"
  | "macros"
  | "named-ranges"
  | "notes"
  | "pivot-tables"
  | "print-settings"
  | "protection"
  | "rich-text"
  | "sheet-objects"
  | "sheet-visibility"
  | "tables-and-filters"
  | "unsupported-cell-style"
  | "unsupported-content"
  | "worksheet-groups";

export interface XlsxCompatibilityWarning {
  code: XlsxCompatibilityWarningCode;
  message: string;
  sheetName?: string;
}

export interface ParsedXlsxWorkbook {
  state: PersistedState;
  warnings: XlsxCompatibilityWarning[];
}

export interface SerializedXlsxWorkbook {
  bytes: Uint8Array;
  warnings: XlsxCompatibilityWarning[];
}
