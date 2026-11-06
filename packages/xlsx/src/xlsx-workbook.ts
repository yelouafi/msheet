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

export type XlsxWarningCode =
  | "charts"
  | "conditional-formats"
  | "custom-colors"
  | "data-validation"
  | "dimensions-approximated"
  | "default-hidden-rows"
  | "external-links"
  | "formula-result"
  | "regional-settings-hint"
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

export interface XlsxWarning {
  code: XlsxWarningCode;
  message: string;
  sheetName?: string;
}

/** @deprecated Use XlsxWarningCode. */
export type XlsxCompatibilityWarningCode = XlsxWarningCode;

/** @deprecated Use XlsxWarning. */
export type XlsxCompatibilityWarning = XlsxWarning;
