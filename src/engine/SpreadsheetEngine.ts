import type { CellCoord, CellData, CellFormat, Worksheet } from "./core/types";
import { cellKey } from "./core/cell-address";
import { DEFAULT_COLS, DEFAULT_ROWS } from "./config";
import type { SpreadsheetDocumentState } from "./document-state";
import { parseInput, recalculate } from "./recalc";
import {
  type DocumentSnapshot,
  cloneDocument,
} from "./history";
import { renameSheetRefsInFormula } from "./formula/sheet-names";
export type {
  SpreadsheetClipboard,
  SpreadsheetClipboardPayload,
} from "./clipboard";

export interface PersistenceAdapter {
  load(): PersistedState | null;
  save(state: PersistedState): void;
}

export interface PersistedState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
}

export interface EngineOptions {
  persistence?: PersistenceAdapter | null;
  rows?: number;
  cols?: number;
}

export type Listener = () => void;

export interface DocumentMutationOptions {
  recalc?: boolean;
}

/**
 * Headless spreadsheet document engine responsible for storing sheets,
 * recalculating formulas, and persisting document snapshots.
 */
export class SpreadsheetEngine {
  private state: SpreadsheetDocumentState;
  private persistence: PersistenceAdapter | null;
  private listeners: Set<Listener> = new Set();
  private sheetCounter = 0;

  /**
   * Creates a new engine with optional persistence and grid sizing settings.
   */
  constructor(options: EngineOptions = {}) {
    this.persistence = options.persistence ?? null;
    const rows = options.rows ?? DEFAULT_ROWS;
    const cols = options.cols ?? DEFAULT_COLS;

    const initial = this.initState();
    this.state = {
      ...initial,
      config: { rows, cols },
    };
  }

  /**
   * Registers a listener that fires after document changes are committed.
   */
  subscribe(listener: Listener): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  /**
   * Returns the current document state.
   */
  getState(): SpreadsheetDocumentState {
    return this.state;
  }

  /**
   * Applies a document mutation, optionally recalculates formulas, and notifies listeners.
   */
  updateDocument(
    action: (document: SpreadsheetDocumentState) => void,
    options: DocumentMutationOptions = {},
  ): void {
    action(this.state);
    if (options.recalc ?? true) {
      this.doRecalc();
    }
    this.state = {
      ...this.state,
      sheets: { ...this.state.sheets },
      sheetOrder: [...this.state.sheetOrder],
    };
    this.notify();
    this.persistState();
  }

  /**
   * Replaces the current document with a history snapshot and recalculates formulas.
   */
  replaceDocument(snapshot: DocumentSnapshot): void {
    this.state = {
      ...this.state,
      ...cloneDocument(snapshot),
    };
    this.doRecalc();
    this.notify();
    this.persistState();
  }

  /**
   * Sets the raw input string for a cell, parsing formulas and clearing empty values.
   */
  setCellInput(sheetId: string, row: number, col: number, input: string): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      const key = cellKey(row, col);
      if (input.trim() === "") {
        delete sheet.cells[key];
        return;
      }

      const cell: CellData = sheet.cells[key] ?? { input: "", value: null };
      cell.input = input;
      parseInput(cell);
      sheet.cells[key] = cell;
    });
  }

  /**
   * Clears the input and computed value for each provided cell coordinate.
   */
  clearCells(sheetId: string, coords: Iterable<CellCoord>): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      for (const coord of coords) {
        const key = cellKey(coord.row, coord.col);
        const cell = sheet.cells[key];
        if (!cell) continue;
        sheet.cells[key] = {
          ...cell,
          input: "",
          value: null,
        };
      }
    });
  }

  /**
   * Merges formatting properties into the provided cells without recalculating formulas.
   */
  formatCells(
    sheetId: string,
    coords: Iterable<CellCoord>,
    format: Partial<CellFormat>,
  ): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;

      for (const coord of coords) {
        const key = cellKey(coord.row, coord.col);
        if (!sheet.cells[key]) {
          sheet.cells[key] = { input: "", value: null };
        }
        sheet.cells[key].format = { ...sheet.cells[key].format, ...format };
      }
    }, { recalc: false });
  }

  /**
   * Adds a new sheet to the document and returns its generated id.
   */
  addSheet(): string {
    const id = this.nextSheetId();
    const name = `Sheet${this.state.sheetOrder.length + 1}`;
    const sheet = this.createSheet(id, name);

    this.updateDocument((document) => {
      document.sheets[id] = sheet;
      document.sheetOrder.push(id);
    });

    return id;
  }

  /**
   * Removes a sheet when at least one sheet remains in the document.
   */
  removeSheet(sheetId: string): boolean {
    if (this.state.sheetOrder.length <= 1) return false;
    if (!this.state.sheets[sheetId]) return false;

    this.updateDocument((document) => {
      delete document.sheets[sheetId];
      document.sheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
    });

    return true;
  }

  /**
   * Renames a sheet and rewrites sheet-qualified formula references across the document.
   */
  renameSheet(sheetId: string, name: string): boolean {
    const sheet = this.state.sheets[sheetId];
    if (!sheet) return false;

    const nextName = name.trim();
    if (!nextName || nextName === sheet.name) return false;
    if (
      Object.values(this.state.sheets).some(
        (other) => other.id !== sheetId && other.name === nextName,
      )
    ) {
      return false;
    }

    this.updateDocument((document) => {
      const targetSheet = document.sheets[sheetId];
      if (!targetSheet) return;

      const previousName = targetSheet.name;
      targetSheet.name = nextName;

      for (const worksheet of Object.values(document.sheets)) {
        for (const cell of Object.values(worksheet.cells)) {
          const nextInput = renameSheetRefsInFormula(
            cell.input,
            previousName,
            nextName,
          );
          if (nextInput !== cell.input) {
            cell.input = nextInput;
            parseInput(cell);
          }
        }
      }
    });

    return true;
  }

  /**
   * Sets the pixel width for a column on a sheet, clamped to a minimum width.
   */
  setColumnWidth(sheetId: string, col: number, width: number): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      sheet.columnWidths[col] = Math.max(30, width);
    }, { recalc: false });
  }

  /**
   * Sets the pixel height for a row on a sheet, clamped to a minimum height.
   */
  setRowHeight(sheetId: string, row: number, height: number): void {
    this.updateDocument((document) => {
      const sheet = document.sheets[sheetId];
      if (!sheet) return;
      sheet.rowHeights[row] = Math.max(16, height);
    }, { recalc: false });
  }

  /**
   * Returns a worksheet by id.
   */
  getSheet(sheetId: string): Worksheet | undefined {
    return this.state.sheets[sheetId];
  }

  /**
   * Returns the stored cell data for a coordinate, if present.
   */
  getCellData(sheetId: string, row: number, col: number): CellData | undefined {
    return this.state.sheets[sheetId]?.cells[cellKey(row, col)];
  }

  private notify(): void {
    for (const fn of this.listeners) fn();
  }

  private nextSheetId(): string {
    return `sheet_${++this.sheetCounter}`;
  }

  private createSheet(id: string, name: string): Worksheet {
    return { id, name, cells: {}, columnWidths: {}, rowHeights: {} };
  }

  private initState(): Pick<SpreadsheetDocumentState, "sheets" | "sheetOrder"> {
    const persisted = this.persistence?.load() ?? null;
    if (persisted) {
      for (const sheet of Object.values(persisted.sheets)) {
        for (const cell of Object.values(sheet.cells)) {
          parseInput(cell as CellData);
        }
      }
      recalculate(
        persisted.sheets as Record<string, Worksheet>,
        persisted.sheetOrder,
      );
      this.sheetCounter = persisted.sheetOrder.length;
      return {
        sheets: persisted.sheets as Record<string, Worksheet>,
        sheetOrder: persisted.sheetOrder,
      };
    }

    const id = this.nextSheetId();
    return {
      sheets: { [id]: this.createSheet(id, "Sheet1") },
      sheetOrder: [id],
    };
  }

  private persistState(): void {
    if (!this.persistence) return;
    const { sheets, sheetOrder } = this.state;
    this.persistence.save({ sheets, sheetOrder });
  }

  private doRecalc(): void {
    recalculate(this.state.sheets, this.state.sheetOrder);
  }
}
