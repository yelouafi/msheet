import { cellKey, parseKey } from "@msheet/core/cell-address";
import { ErrorType, SpreadsheetError, isError } from "@msheet/core/errors";
import { numericToApproxNumber } from "@msheet/core/numeric";
import { DEFAULT_COLS, DEFAULT_ROWS } from "@msheet/core/spreadsheet-defaults";
import type { CellData, CellValue, Worksheet } from "@msheet/core/types";
import {
  OoxmlArchiveError,
  OoxmlPackageError,
  OoxmlXmlError,
  readOoxmlArchive,
  writeOoxmlArchive,
} from "@msheet/ooxml";
import type { PersistedState } from "./SpreadsheetEngine";
import {
  DEFAULT_WORKSHEET_PRINT_SETTINGS,
  normalizeWorksheetPrintSettings,
} from "./print-settings";
import { decodeXlsxCoreWorkbook } from "./spreadsheetml-reader";
import { encodeXlsxCoreWorkbook } from "./spreadsheetml-writer";
import type {
  XlsxCoreCellRecord,
  XlsxCoreCellValue,
  XlsxCoreWorkbookRecord,
  XlsxCoreWorksheetRecord,
} from "./xlsx-core-records";
import {
  XlsxWorkbookFormatError,
  type ParsedXlsxWorkbook,
  type SerializedXlsxWorkbook,
  type XlsxCompatibilityWarning,
  type XlsxCompatibilityWarningCode,
} from "./xlsx-workbook";

class WarningBag {
  private readonly warnings = new Map<string, XlsxCompatibilityWarning>();

  add(code: XlsxCompatibilityWarningCode, message: string, sheetName?: string): void {
    const key = `${code}:${sheetName ?? "workbook"}`;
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

function mapOoxmlError(cause: unknown): XlsxWorkbookFormatError {
  if (cause instanceof XlsxWorkbookFormatError) return cause;
  if (cause instanceof OoxmlArchiveError && cause.code === "file-too-large") {
    return new XlsxWorkbookFormatError("file-too-large", cause.message);
  }
  if (
    cause instanceof OoxmlArchiveError
    || cause instanceof OoxmlPackageError
    || cause instanceof OoxmlXmlError
  ) {
    return new XlsxWorkbookFormatError("invalid-file", cause.message);
  }
  return new XlsxWorkbookFormatError(
    "invalid-file",
    cause instanceof Error ? cause.message : "The XLSX workbook could not be processed.",
  );
}

function countFractionDigits(value: number): number {
  const text = Math.abs(value).toString().toLowerCase();
  if (text.includes("e-")) {
    const [mantissa, exponentText] = text.split("e-");
    return Math.min(15, Number(exponentText) + (mantissa?.split(".")[1]?.length ?? 0));
  }
  return Math.min(15, text.split(".")[1]?.length ?? 0);
}

function isKnownError(value: string): value is ErrorType {
  return (Object.values(ErrorType) as string[]).includes(value);
}

function coreValueToCellValue(
  value: XlsxCoreCellValue | undefined,
  warnings: WarningBag,
  sheetName: string,
): CellValue {
  if (!value) return null;
  switch (value.kind) {
    case "string":
      return value.value;
    case "number":
      return { kind: "number", value: value.value };
    case "boolean":
      return value.value;
    case "date": {
      const timestamp = Date.parse(value.value);
      return {
        kind: "number",
        value: (timestamp - Date.UTC(1899, 11, 30)) / (24 * 60 * 60 * 1_000),
      };
    }
    case "error":
      if (isKnownError(value.value)) return new SpreadsheetError(value.value);
      warnings.add(
        "formula-result",
        "An unsupported Excel error value was imported as text.",
        sheetName,
      );
      return value.value;
  }
}

function coreCellToCellData(
  cell: XlsxCoreCellRecord,
  warnings: WarningBag,
  sheetName: string,
): CellData | null {
  const value = coreValueToCellValue(cell.value, warnings, sheetName);
  if (cell.formula) {
    if (cell.formula.expression === null) return value === null
      ? null
      : coreLiteralToCellData(cell.value, value);
    return {
      input: `=${cell.formula.expression}`,
      value,
      source: { kind: "formula" },
    };
  }
  return coreLiteralToCellData(cell.value, value);
}

function coreLiteralToCellData(
  sourceValue: XlsxCoreCellValue | undefined,
  value: CellValue,
): CellData | null {
  if (!sourceValue) return null;
  switch (sourceValue.kind) {
    case "string":
      return { input: sourceValue.value, value, source: { kind: "text" } };
    case "number":
      return {
        input: String(sourceValue.value),
        value,
        source: {
          kind: "number",
          fractionDigits: countFractionDigits(sourceValue.value),
          isPercent: false,
        },
      };
    case "boolean":
      return {
        input: sourceValue.value ? "TRUE" : "FALSE",
        value,
        source: { kind: "boolean" },
      };
    case "date": {
      const time = new Date(sourceValue.value);
      const temporalKind = time.getUTCHours() === 0
        && time.getUTCMinutes() === 0
        && time.getUTCSeconds() === 0
        && time.getUTCMilliseconds() === 0
        ? "date"
        : "date-time";
      return {
        input: sourceValue.value,
        value,
        source: { kind: "temporal", temporalKind },
      };
    }
    case "error":
      return { input: sourceValue.value, value };
  }
}

function coreWorksheetToWorksheet(
  source: XlsxCoreWorksheetRecord,
  sheetId: string,
  warnings: WarningBag,
): Worksheet {
  const cells: Record<string, CellData> = {};
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of source.cells) {
    const data = coreCellToCellData(cell, warnings, source.name);
    if (data) cells[cellKey(cell.row, cell.col)] = data;
    maxRow = Math.max(maxRow, cell.row + 1);
    maxCol = Math.max(maxCol, cell.col + 1);
  }
  const merges = Object.fromEntries(source.merges.map((merge) => {
    maxRow = Math.max(maxRow, merge.end.row + 1);
    maxCol = Math.max(maxCol, merge.end.col + 1);
    return [cellKey(merge.start.row, merge.start.col), merge];
  }));
  if (source.visibility === "very-hidden") {
    warnings.add(
      "sheet-visibility",
      "Very-hidden worksheets are imported as ordinarily hidden worksheets.",
      source.name,
    );
  }
  return {
    id: sheetId,
    name: source.name,
    visibility: source.visibility === "visible" ? "visible" : "hidden",
    showGridlines: source.showGridlines,
    gridRows: Math.max(DEFAULT_ROWS, maxRow),
    gridCols: Math.max(DEFAULT_COLS, maxCol),
    cells,
    borderEdges: {},
    merges,
    columnWidths: {},
    rowHeights: {},
    hiddenColumns: {},
    hiddenRows: {},
    filteredRows: {},
    frozenRows: source.frozenRows,
    frozenColumns: source.frozenColumns,
  };
}

function coreWorkbookToState(
  source: XlsxCoreWorkbookRecord,
  warnings: WarningBag,
): PersistedState {
  const sheets: Record<string, Worksheet> = {};
  const sheetOrder: string[] = [];
  let rows = DEFAULT_ROWS;
  let cols = DEFAULT_COLS;
  source.sheets.forEach((sheet, index) => {
    const sheetId = `sheet-${index + 1}`;
    const mapped = coreWorksheetToWorksheet(sheet, sheetId, warnings);
    sheets[sheetId] = mapped;
    sheetOrder.push(sheetId);
    rows = Math.max(rows, mapped.gridRows ?? DEFAULT_ROWS);
    cols = Math.max(cols, mapped.gridCols ?? DEFAULT_COLS);
  });
  return {
    sheets,
    sheetOrder,
    config: { rows, cols },
    namedRanges: {},
    tables: {},
    pivotSources: {},
    pivotTables: {},
    sheetObjects: {},
    customColors: [],
  };
}

function cellValueToCore(value: CellValue): XlsxCoreCellValue | undefined {
  if (value === null) return undefined;
  if (typeof value === "string") return { kind: "string", value };
  if (typeof value === "boolean") return { kind: "boolean", value };
  if (isError(value)) return { kind: "error", value: value.type };
  return { kind: "number", value: numericToApproxNumber(value) };
}

function stateCellToCore(
  cell: CellData,
  row: number,
  col: number,
  warnings: WarningBag,
  sheetName: string,
): XlsxCoreCellRecord | null {
  if (cell.format) {
    warnings.add(
      "unsupported-cell-style",
      "Cell styles are not exported by the first-party core codec yet.",
      sheetName,
    );
  }
  if (cell.spill) {
    warnings.add(
      "formula-result",
      "Dynamic-array spill metadata is not exported by the first-party core codec yet.",
      sheetName,
    );
  }
  const value = cellValueToCore(cell.value);
  const trimmedInput = cell.input.trimStart();
  const isFormula = cell.source?.kind === "formula" || trimmedInput.startsWith("=");
  if (isFormula) {
    if (!trimmedInput.startsWith("=")) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Formula cell ${cellReferenceForMessage(row, col)} has no formula expression.`,
      );
    }
    return {
      row,
      col,
      ...(value ? { value } : {}),
      formula: { kind: "ordinary", expression: trimmedInput.slice(1) },
    };
  }
  if (!value) return null;
  if (cell.source?.kind === "temporal") {
    warnings.add(
      "unsupported-cell-style",
      "Date and time display formats are not exported by the first-party core codec yet.",
      sheetName,
    );
  }
  return { row, col, value };
}

function cellReferenceForMessage(row: number, col: number): string {
  return `row ${row + 1}, column ${col + 1}`;
}

function addUnsupportedExportWarnings(
  state: PersistedState,
  warnings: WarningBag,
): void {
  if (Object.keys(state.namedRanges ?? {}).length > 0) {
    warnings.add("named-ranges", "Named ranges are not exported by the first-party core codec yet.");
  }
  if (Object.keys(state.tables ?? {}).length > 0) {
    warnings.add("tables-and-filters", "Tables are not exported by the first-party core codec yet.");
  }
  if (Object.keys(state.pivotSources ?? {}).length > 0 || Object.keys(state.pivotTables ?? {}).length > 0) {
    warnings.add("pivot-tables", "PivotTables are not exported by the first-party core codec yet.");
  }
  if (Object.keys(state.sheetObjects ?? {}).length > 0) {
    warnings.add("sheet-objects", "Sheet objects are not exported by the first-party core codec yet.");
  }
  if ((state.customColors?.length ?? 0) > 0) {
    warnings.add("custom-colors", "Custom colors are not exported by the first-party core codec yet.");
  }
}

function stateWorksheetToCore(
  sheet: Worksheet,
  warnings: WarningBag,
): XlsxCoreWorksheetRecord {
  const cells: XlsxCoreCellRecord[] = [];
  for (const [key, cell] of Object.entries(sheet.cells)) {
    const coord = parseKey(key);
    if (!Number.isInteger(coord.row) || !Number.isInteger(coord.col)) {
      throw new XlsxWorkbookFormatError("invalid-file", "A workbook contains an invalid cell key.");
    }
    const record = stateCellToCore(cell, coord.row, coord.col, warnings, sheet.name);
    if (record) cells.push(record);
  }
  cells.sort((left, right) => left.row - right.row || left.col - right.col);
  if (
    Object.keys(sheet.columnWidths).length > 0
    || Object.keys(sheet.rowHeights).length > 0
    || Object.keys(sheet.hiddenColumns ?? {}).length > 0
    || Object.keys(sheet.hiddenRows ?? {}).length > 0
    || (sheet.rowGroups?.length ?? 0) > 0
    || (sheet.columnGroups?.length ?? 0) > 0
  ) {
    warnings.add("dimensions-approximated", "Worksheet dimensions and groups are not exported by the first-party core codec yet.", sheet.name);
  }
  if (Object.keys(sheet.borderEdges).length > 0) {
    warnings.add("unsupported-cell-style", "Cell borders are not exported by the first-party core codec yet.", sheet.name);
  }
  if (sheet.filters) {
    warnings.add("tables-and-filters", "Worksheet filters are not exported by the first-party core codec yet.", sheet.name);
  }
  if ((sheet.conditionalFormats?.length ?? 0) > 0) {
    warnings.add("conditional-formats", "Conditional formats are not exported by the first-party core codec yet.", sheet.name);
  }
  if ((sheet.dataValidationRules?.length ?? 0) > 0) {
    warnings.add("data-validation", "Data validation is not exported by the first-party core codec yet.", sheet.name);
  }
  if (
    sheet.printSettings
    && JSON.stringify(normalizeWorksheetPrintSettings(sheet.printSettings))
      !== JSON.stringify(DEFAULT_WORKSHEET_PRINT_SETTINGS)
  ) {
    warnings.add("print-settings", "Print settings are not exported by the first-party core codec yet.", sheet.name);
  }
  return {
    name: sheet.name,
    visibility: sheet.visibility === "hidden" ? "hidden" : "visible",
    showGridlines: sheet.showGridlines !== false,
    frozenRows: sheet.frozenRows ?? 0,
    frozenColumns: sheet.frozenColumns ?? 0,
    cells,
    merges: Object.values(sheet.merges),
  };
}

function stateToCoreWorkbook(
  state: PersistedState,
  warnings: WarningBag,
): XlsxCoreWorkbookRecord {
  if (state.sheetOrder.length === 0) {
    throw new XlsxWorkbookFormatError(
      "empty-workbook",
      "A workbook must contain at least one worksheet before XLSX export.",
    );
  }
  addUnsupportedExportWarnings(state, warnings);
  const sheets = state.sheetOrder.map((sheetId) => {
    const sheet = state.sheets[sheetId];
    if (!sheet) {
      throw new XlsxWorkbookFormatError(
        "invalid-file",
        `Workbook sheet ${JSON.stringify(sheetId)} is missing.`,
      );
    }
    return stateWorksheetToCore(sheet, warnings);
  });
  return {
    dateSystem: "1900",
    calculationMode: "automatic",
    fullCalculationOnLoad: true,
    sheets,
  };
}

export async function parseXlsxWorkbookFirstParty(
  input: ArrayBuffer | Uint8Array,
): Promise<ParsedXlsxWorkbook> {
  try {
    const pkg = await readOoxmlArchive(input);
    const decoded = decodeXlsxCoreWorkbook(pkg);
    const warnings = new WarningBag();
    warnings.addAll(decoded.warnings);
    return {
      state: coreWorkbookToState(decoded.workbook, warnings),
      warnings: warnings.values(),
    };
  } catch (cause) {
    throw mapOoxmlError(cause);
  }
}

export async function serializeXlsxWorkbookFirstParty(
  state: PersistedState,
): Promise<SerializedXlsxWorkbook> {
  try {
    const warnings = new WarningBag();
    const workbook = stateToCoreWorkbook(state, warnings);
    const pkg = encodeXlsxCoreWorkbook(workbook);
    return {
      bytes: await writeOoxmlArchive(pkg),
      warnings: warnings.values(),
    };
  } catch (cause) {
    throw mapOoxmlError(cause);
  }
}
