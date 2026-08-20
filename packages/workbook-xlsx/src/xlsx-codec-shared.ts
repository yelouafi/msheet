import type {
  XlsxCompatibilityWarning,
  XlsxCompatibilityWarningCode,
} from "@msheet/xlsx";

export const EXCEL_COLUMN_CHARACTER_PIXELS = 7;
export const EXCEL_COLUMN_PADDING_PIXELS = 5;
export const POINTS_TO_PIXELS = 96 / 72;
export const DATE_1904_SERIAL_OFFSET = 1_462;
export const EXCEL_EPOCH_MILLISECONDS = Date.UTC(1899, 11, 30);
export const DAY_MILLISECONDS = 24 * 60 * 60 * 1_000;
export const MAX_XLSX_ROWS = 1_048_576;
export const MAX_XLSX_COLUMNS = 16_384;
export const MAX_XLSX_NAMED_RANGE_CELLS = 100_000;
export const MAX_XLSX_HYPERLINK_CELLS = 100_000;
export const MAX_XLSX_NOTES_PER_SHEET = 100_000;
export const MAX_XLSX_DATA_VALIDATION_LITERAL_LIST_LENGTH = 255;
export const MAX_XLSX_DATA_VALIDATION_TITLE_LENGTH = 32;
export const MAX_XLSX_DATA_VALIDATION_PROMPT_LENGTH = 255;
export const MAX_XLSX_DATA_VALIDATION_ERROR_LENGTH = 225;

export class WarningBag {
  private readonly warnings = new Map<string, XlsxCompatibilityWarning>();

  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void {
    const key = JSON.stringify([code, sheetName ?? null, message]);
    if (!this.warnings.has(key)) {
      this.warnings.set(key, {
        code,
        message,
        ...(sheetName ? { sheetName } : {}),
      });
    }
  }

  addAll(warnings: readonly XlsxCompatibilityWarning[]): void {
    for (const warning of warnings) {
      this.add(warning.code, warning.message, warning.sheetName);
    }
  }

  values(): XlsxCompatibilityWarning[] {
    return [...this.warnings.values()];
  }
}

export function quoteExcelSheetName(name: string): string {
  return /^[_\p{L}][_\p{L}\p{N}.]*$/u.test(name)
    ? name
    : "'" + name.replace(/'/g, "''") + "'";
}
