import type { DeepReadonly } from "@msheet/core/readonly";
import {
  createConditionalFormatEvaluationCache,
  getEffectiveCellData,
} from "@msheet/conditional-formatting";
import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import type {CellWrite, CellWriteResult, SpreadsheetDocumentState, SpreadsheetEngine} from "@msheet/workbook";
import type {DelimitedTextDelimiter} from "@msheet/core/delimited-text";
import {serializeDelimitedText} from "@msheet/core/delimited-text";
import { createCellDisplayResolver } from "./cell-display";

export interface SpreadsheetDelimitedTextImportOptions {
  rows: readonly (readonly string[])[];
  sheetName: string;
}

export interface SpreadsheetDelimitedTextImportResult {
  columnCount: number;
  sheetId: string;
  sheetName: string;
  truncated: boolean;
  writtenCellCount: number;
  rowCount: number;
  /** Present when the destination write was rejected; callers must not treat the import as committed. */
  writeResult?: CellWriteResult;
}

export interface SpreadsheetDelimitedTextExportOptions {
  delimiter: DelimitedTextDelimiter;
}

export interface SpreadsheetDelimitedTextExportResult {
  sheetId: string;
  sheetName: string;
  text: string;
}

export interface DelimitedTextSessionState {
  activeSheetId: string;
}

export interface DelimitedTextSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  selection?: SelectionState;
}

export interface DelimitedTextSessionContext {
  readonly engine: SpreadsheetEngine;
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  dismissClipboardOverlay(): void;
  getDocumentState(): DeepReadonly<SpreadsheetDocumentState>;
  getState(): DelimitedTextSessionState;
  resetEditingState(sheetId: string): DelimitedTextSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): void;
  setState(partial: DelimitedTextSessionStatePatch): void;
}

export interface SpreadsheetDelimitedTextSessionApi {
  exportActiveSheet(options: SpreadsheetDelimitedTextExportOptions): SpreadsheetDelimitedTextExportResult;
  importRows(options: SpreadsheetDelimitedTextImportOptions): SpreadsheetDelimitedTextImportResult;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };
const DEFAULT_IMPORTED_SHEET_NAME = "Imported";

export class DelimitedTextSessionFacet implements SpreadsheetDelimitedTextSessionApi {
  constructor(private readonly context: DelimitedTextSessionContext) {}

  importRows(options: SpreadsheetDelimitedTextImportOptions): SpreadsheetDelimitedTextImportResult {
    const requiredRows = options.rows.length;
    const requiredCols = options.rows.reduce(
      (max, row) => Math.max(max, row.length),
      0,
    );
    const sheetName = this.resolveUniqueSheetName(options.sheetName);
    const sheetId = this.context.engine.addSheet();
    this.context.engine.ensureSheetGridSize(sheetId, requiredRows, requiredCols);
    const { rows: maxRows, cols: maxCols } = this.context.engine.getSheetGridSize(sheetId);
    const sheet = this.context.engine.getSheet(sheetId);
    if (sheet && sheet.name !== sheetName) {
      this.context.engine.renameSheet(sheetId, sheetName);
    }

    const writes: CellWrite[] = [];
    let rowCount = 0;
    let columnCount = 0;
    let truncated = options.rows.length > maxRows;

    for (let rowIndex = 0; rowIndex < options.rows.length && rowIndex < maxRows; rowIndex += 1) {
      const row = options.rows[rowIndex];
      rowCount += 1;
      columnCount = Math.max(columnCount, Math.min(row.length, maxCols));
      if (row.length > maxCols) {
        truncated = true;
      }

      for (let colIndex = 0; colIndex < row.length && colIndex < maxCols; colIndex += 1) {
        const input = row[colIndex];
        if (input === "") continue;
        writes.push({
          kind: "input",
          sheetId,
          row: rowIndex,
          col: colIndex,
          input,
        });
      }
    }

    const writeResult: CellWriteResult = writes.length > 0
      ? this.context.engine.writeCells(writes, { formulaPlan: "rebuild" })
      : { ok: true };
    if (!writeResult.ok) {
      this.context.engine.removeSheet(sheetId);
      return {
        columnCount,
        rowCount,
        sheetId,
        sheetName,
        truncated,
        writtenCellCount: 0,
        writeResult,
      };
    }

    this.context.setSelectionFocus(FIRST_CELL, sheetId);
    this.context.setState({
      activeSheetId: sheetId,
      selection: this.context.buildSelectionState(FIRST_CELL, FIRST_CELL, sheetId),
      ...this.context.resetEditingState(sheetId),
    });
    this.context.dismissClipboardOverlay();

    return {
      columnCount,
      rowCount,
      sheetId,
      sheetName: this.context.engine.getSheet(sheetId)?.name ?? sheetName,
      truncated,
      writtenCellCount: writes.length,
    };
  }

  exportActiveSheet(
    options: SpreadsheetDelimitedTextExportOptions,
  ): SpreadsheetDelimitedTextExportResult {
    const { activeSheetId } = this.context.getState();
    const sheet = this.context.engine.getSheet(activeSheetId);
    const sheetName = sheet?.name ?? activeSheetId;
    const usedRange = this.context.engine.getUsedRange(activeSheetId);
    if (!sheet || !usedRange) {
      return {
        sheetId: activeSheetId,
        sheetName,
        text: "",
      };
    }

    const document = this.context.engine.getState();
    const settings = this.context.engine.getSettings();
    const displayResolver = createCellDisplayResolver(
      settings.locale,
      settings.dateOrderPreference,
      settings.decimalSeparator,
      settings.thousandsSeparator,
      settings.functionLanguage,
    );
    const conditionalFormatCache = createConditionalFormatEvaluationCache();
    const rows: string[][] = [];

    for (let rowIndex = usedRange.topLeft.row; rowIndex <= usedRange.bottomRight.row; rowIndex += 1) {
      const row: string[] = [];
      for (let colIndex = usedRange.topLeft.col; colIndex <= usedRange.bottomRight.col; colIndex += 1) {
        const cell = getEffectiveCellData(
          sheet,
          { row: rowIndex, col: colIndex },
          {
            cache: conditionalFormatCache,
            dateOrderPreference: settings.dateOrderPreference,
            decimalSeparator: settings.decimalSeparator,
            functionRegistry: this.context.engine.getFormulaFunctionRegistry(),
            locale: settings.locale,
            namedRanges: document.namedRanges,
            sheetOrder: document.sheetOrder,
            sheets: document.sheets,
            thousandsSeparator: settings.thousandsSeparator,
          },
        );
        row.push(displayResolver(cell).text);
      }
      rows.push(row);
    }

    return {
      sheetId: activeSheetId,
      sheetName,
      text: serializeDelimitedText(rows, { delimiter: options.delimiter }),
    };
  }

  private resolveUniqueSheetName(name: string): string {
    const baseName = normalizeImportedSheetName(name);
    const existingNames = new Set(
      Object.values(this.context.getDocumentState().sheets).map((sheet) => sheet.name),
    );
    if (!existingNames.has(baseName)) return baseName;

    for (let suffix = 2; suffix < Number.MAX_SAFE_INTEGER; suffix += 1) {
      const candidate = `${baseName} ${suffix}`;
      if (!existingNames.has(candidate)) return candidate;
    }

    return baseName;
  }
}

function normalizeImportedSheetName(name: string): string {
  const normalized = name.replace(/[\u0000-\u001f]/g, " ").replace(/\s+/g, " ").trim();
  return normalized || DEFAULT_IMPORTED_SHEET_NAME;
}
