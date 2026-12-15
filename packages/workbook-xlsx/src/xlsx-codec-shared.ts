import type {CellCoord, CellRange} from "@msheet/core/types";
import {isCellCoordinate, labelToCoord} from "@msheet/core/cell-address";
import {parse} from "@msheet/formula-language";
import {tokenize} from "@msheet/formula/tokenizer";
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

/** A repaired name must be distinct at both boundaries. Neither case fold is
 * sufficient alone (for example, uppercasing merges ß/SS; NFC merges é/é).
 */
export class XlsxNameSet {
  private readonly runtimeNames = new Set<string>();
  private readonly exportNames = new Set<string>();

  constructor(names: Iterable<string> = [], private readonly runtimeKey = (name: string) => name.trim().toUpperCase()) {
    for (const name of names) this.add(name);
  }

  has(name: string): boolean {
    return this.runtimeNames.has(this.runtimeKey(name)) || this.exportNames.has(name.normalize("NFC").toLowerCase());
  }

  add(name: string): void {
    this.runtimeNames.add(this.runtimeKey(name));
    this.exportNames.add(name.normalize("NFC").toLowerCase());
  }
}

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
  const cell = /^[A-Z]{1,3}[1-9]\d*$/i.test(name) ? labelToCoord(name) : null;
  if (/^[_\p{L}][_\p{L}\p{N}]*$/u.test(name)
    && !/^(?:TRUE|FALSE|R|C|R\d*C\d*)$/i.test(name)
    && !(cell && isCellCoordinate(cell.row, cell.col))) {
    // Qualifiers have different tokenization from standalone names: Sheet2
    // is safe here, while localized booleans still need quotes.
    try {
      const ast = parse(tokenize(`${name}!A1`, {decimalSeparator: "."}));
      if (ast.type === "cellRef" && ast.ref.sheet === name) return name;
    } catch { /* Quote names the parser cannot read back exactly. */ }
  }
  return "'" + name.replace(/'/g, "''") + "'";
}

/** Excel interprets CF and DV formulas at the sqref bounding-box top-left,
 * which can lie outside every covered area. Area ordering has no meaning. */
export function xlsxRuleFormulaAnchor(ranges: readonly CellRange[]): CellCoord | undefined {
  if (!ranges.length) return undefined;
  let row = Infinity, col = Infinity;
  for (const range of ranges) {
    row = Math.min(row, range.start.row, range.end.row);
    col = Math.min(col, range.start.col, range.end.col);
  }
  return {row, col};
}
