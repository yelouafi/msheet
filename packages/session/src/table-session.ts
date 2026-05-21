import { colToLetter } from "@msheet/core/cell-address";
import {
  isCoordInBounds,
  isSingleCellBounds,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { getSelectionBounds } from "@msheet/core/selection";
import {
  getSpreadsheetTableBounds,
  getSpreadsheetTableDataBodyBounds,
  getSpreadsheetTableVisibleBounds,
} from "@msheet/core/tables";
import type {
  CellCoord,
  SelectionState,
  SpreadsheetTable,
  SpreadsheetTableStyleOptions,
  SpreadsheetTableTotalFunction,
  SpreadsheetTableTotalRowCommand,
} from "@msheet/core/types";
import type {
  CreateSpreadsheetTableOptions,
  SpreadsheetGoToErrorCode,
  SpreadsheetTableRemoveDuplicatesResult,
  SpreadsheetTableSortKey,
  SpreadsheetTableSortResult,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetCreateTableErrorCode =
  | SpreadsheetGoToErrorCode
  | "invalidTableRange";

export type SpreadsheetCreateTableResult =
  | {
      ok: true;
      table: SpreadsheetTable;
    }
  | {
      ok: false;
      code: SpreadsheetCreateTableErrorCode;
    };

export interface SpreadsheetCreateTableCommand {
  kind: "createTableFromReference";
  hasHeaders: boolean;
  reference: string;
}

export interface SpreadsheetTableTotalRowCommandModel {
  createSetTotalCommand: (
    totalFunction: SpreadsheetTableTotalFunction,
  ) => SpreadsheetTableTotalRowCommand;
  dispatchCommand: (command: SpreadsheetTableTotalRowCommand) => boolean;
}

export type SpreadsheetTableStructureCommand =
  | {
      bounds: RectBounds;
      kind: "resizeTable";
      tableId: string;
    }
  | {
      columnIdOrIndex: string | number;
      kind: "setTableColumnTotal";
      tableId: string;
      totalFunction: SpreadsheetTableTotalFunction;
    };

export type SpreadsheetToolbarTableCommand =
  | {
      kind: "removeTable";
      tableId: string;
    }
  | {
      kind: "removeTableDuplicates";
      columnIndexes: readonly number[];
      tableId: string;
    }
  | {
      kind: "renameTable";
      name: string;
      tableId: string;
    }
  | {
      kind: "setTableStyleOption";
      option: keyof SpreadsheetTableStyleOptions;
      tableId: string;
      value: boolean;
    }
  | {
      kind: "setTableTotalRow";
      tableId: string;
      value: boolean;
    }
  | {
      kind: "sortTableByColumns";
      sortKeys: readonly SpreadsheetTableSortKey[];
      tableId: string;
    };

export interface TableSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface TableSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selection?: SelectionState;
}

export interface TableSessionContext
  extends SessionKernel<TableSessionState, TableSessionStatePatch> {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  isFormulaMode(): boolean;
  resetEditingState(sheetId: string): TableSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): CellCoord;
}

export interface SpreadsheetTableSessionApi {
  canEditActiveColumns(): boolean;
  canEditActiveRows(): boolean;
  createFromCurrentRegion(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null;
  createFromReference(
    input: string,
    options?: CreateSpreadsheetTableOptions,
  ): SpreadsheetCreateTableResult;
  createFromSelection(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null;
  deleteColumns(): boolean;
  deleteRows(): boolean;
  dispatchCreateCommand(command: unknown): SpreadsheetCreateTableResult;
  dispatchStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null;
  dispatchToolbarCommand(command: unknown): boolean;
  dispatchTotalRowCommand(command: SpreadsheetTableTotalRowCommand): boolean;
  executeCreateCommand(command: SpreadsheetCreateTableCommand): SpreadsheetCreateTableResult;
  executeStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null;
  executeToolbarCommand(command: SpreadsheetToolbarTableCommand): boolean;
  executeTotalRowCommand(command: SpreadsheetTableTotalRowCommand): SpreadsheetTable | null;
  getActiveTable(): SpreadsheetTable | null;
  getCreateRangeLabel(): string;
  getTotalRowCommandModel(tableId: string, columnIndex: number): SpreadsheetTableTotalRowCommandModel;
  insertColumnsLeft(): boolean;
  insertColumnsRight(): boolean;
  insertRowsAbove(): boolean;
  insertRowsBelow(): boolean;
  remove(tableIdOrName: string): boolean;
  removeDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null;
  rename(tableIdOrName: string, name: string): boolean;
  resize(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null;
  setColumnTotal(
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): SpreadsheetTable | null;
  setStyleOptions(
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ): SpreadsheetTable | null;
  setTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null;
  sortByColumns(
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null;
}

/** @internal Cross-facet coordination surface used by SpreadsheetSession composition. */
export interface TableSessionInternalApi {
  tabWithinActiveTable(shift?: boolean): boolean;
}

interface ActiveTableBodyRowContext {
  bodyStartRow: number;
  rowCount: number;
  rowIndex: number;
  table: SpreadsheetTable;
}

interface ActiveTableColumnContext {
  columnCount: number;
  columnIndex: number;
  table: SpreadsheetTable;
}

interface ActiveTableTabContext {
  dataBodyBounds: RectBounds;
  table: SpreadsheetTable;
  tableBounds: RectBounds;
}

export class TableSessionFacet implements SpreadsheetTableSessionApi {
  readonly internal: TableSessionInternalApi;

  constructor(private readonly context: TableSessionContext) {
    this.internal = {
      tabWithinActiveTable: (shift) => this.tabWithinActiveTable(shift),
    };
  }

  canEditActiveColumns(): boolean {
    return this.getActiveTableColumnContext() !== null;
  }

  canEditActiveRows(): boolean {
    return this.getActiveTableBodyRowContext() !== null;
  }

  createFromCurrentRegion(
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetTable | null {
    const state = this.context.getState();
    const bounds = this.context.engine.getCurrentRegion(
      state.activeSheetId,
      state.selection.activeCell,
    );
    if (!bounds) return null;

    return this.createFromBounds(state.activeSheetId, bounds, options);
  }

  createFromReference(
    input: string,
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetCreateTableResult {
    const target = this.context.engine.resolveGoToTarget(
      stripFormulaPrefix(input),
      this.context.getState().activeSheetId,
    );
    if (!target.ok) return target;
    if (target.target.kind === "special") {
      return { ok: false, code: "invalidReference" };
    }

    const table = this.createFromBounds(
      target.target.sheetId,
      normalizeBounds(target.target.range),
      options,
    );
    if (!table) return { ok: false, code: "invalidTableRange" };

    return { ok: true, table };
  }

  createFromSelection(
    options: CreateSpreadsheetTableOptions = {},
  ): SpreadsheetTable | null {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return null;

    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    const bounds = isSingleCellBounds(selectionBounds)
      ? this.context.engine.getCurrentRegion(state.activeSheetId, state.selection.activeCell)
      : selectionBounds;
    if (!bounds) return null;

    return this.createFromBounds(state.activeSheetId, bounds, options);
  }

  deleteColumns(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.deleteTableColumns(
        context.table.id,
        context.columnIndex,
        context.columnCount,
      ),
      (updated) => updated !== null,
    );
    if (!table) return false;

    const tableBounds = getSpreadsheetTableBounds(table);
    const nextColumnCount = tableBounds.bottomRight.col - tableBounds.topLeft.col + 1;
    this.selectTableColumns(table, Math.min(context.columnIndex, nextColumnCount - 1), 1);
    return true;
  }

  deleteRows(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.deleteTableRows(context.table.id, context.rowIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    const nextBodyBounds = getSpreadsheetTableDataBodyBounds(table);
    const targetRow = nextBodyBounds
      ? Math.min(context.bodyStartRow + context.rowIndex, nextBodyBounds.bottomRight.row)
      : getSpreadsheetTableBounds(table).topLeft.row;
    this.selectTableRows(table, targetRow, 1);
    return true;
  }

  executeCreateCommand(command: SpreadsheetCreateTableCommand): SpreadsheetCreateTableResult {
    switch (command.kind) {
      case "createTableFromReference":
        return this.createFromReference(command.reference, {
          hasHeaders: command.hasHeaders,
        });
    }
  }

  dispatchCreateCommand(command: unknown): SpreadsheetCreateTableResult {
    if (!isSpreadsheetCreateTableCommand(command)) {
      return { ok: false, code: "invalidReference" };
    }

    const result = this.executeCreateCommand(command);
    if (result.ok) {
      this.context.dismissClipboardOverlay();
    }
    return result;
  }

  executeStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null {
    switch (command.kind) {
      case "resizeTable":
        return this.resize(command.tableId, command.bounds);
      case "setTableColumnTotal":
        return this.setColumnTotal(
          command.tableId,
          command.columnIdOrIndex,
          command.totalFunction,
        );
    }
  }

  dispatchStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null {
    const table = this.executeStructureCommand(command);
    if (table) {
      this.context.dismissClipboardOverlay();
    }
    return table;
  }

  executeToolbarCommand(command: SpreadsheetToolbarTableCommand): boolean {
    switch (command.kind) {
      case "removeTable":
        return this.remove(command.tableId);
      case "removeTableDuplicates":
        return this.removeDuplicates(command.tableId, command.columnIndexes) !== null;
      case "renameTable":
        return this.rename(command.tableId, command.name);
      case "setTableStyleOption":
        return this.setStyleOptions(command.tableId, {
          [command.option]: command.value,
        }) !== null;
      case "setTableTotalRow":
        return this.setTotalRow(command.tableId, command.value) !== null;
      case "sortTableByColumns":
        return this.sortByColumns(command.tableId, command.sortKeys) !== null;
    }
  }

  dispatchToolbarCommand(command: unknown): boolean {
    if (!isSpreadsheetToolbarTableCommand(command)) return false;

    const changed = this.executeToolbarCommand(command);
    if (changed) {
      this.context.dismissClipboardOverlay();
    }
    return changed;
  }

  executeTotalRowCommand(command: SpreadsheetTableTotalRowCommand): SpreadsheetTable | null {
    switch (command.kind) {
      case "setTableColumnTotal":
        return this.setColumnTotal(
          command.tableId,
          command.columnIndex,
          command.totalFunction,
        );
    }
  }

  dispatchTotalRowCommand(command: SpreadsheetTableTotalRowCommand): boolean {
    const table = this.executeTotalRowCommand(command);
    if (table) {
      this.context.dismissClipboardOverlay();
    }
    return table !== null;
  }

  getActiveTable(): SpreadsheetTable | null {
    const state = this.context.getState();
    if (state.editingCell) return null;
    return findCurrentStructuredReferenceTable(
      this.context.engine.getState().tables,
      state.activeSheetId,
      state.selection.activeCell,
    ) ?? null;
  }

  getCreateRangeLabel(): string {
    const state = this.context.getState();
    const selectionBounds = state.selection.ranges.length === 1
      ? normalizeBounds(getSelectionBounds(state.selection))
      : null;
    const bounds = selectionBounds && isSingleCellBounds(selectionBounds)
      ? this.context.engine.getCurrentRegion(state.activeSheetId, state.selection.activeCell)
      : selectionBounds;
    const fallback = {
      topLeft: { ...state.selection.activeCell },
      bottomRight: { ...state.selection.activeCell },
    };

    return `=${formatAbsoluteRangeLabel(bounds ?? fallback)}`;
  }

  getTotalRowCommandModel(
    tableId: string,
    columnIndex: number,
  ): SpreadsheetTableTotalRowCommandModel {
    return {
      createSetTotalCommand: (totalFunction) => ({
        kind: "setTableColumnTotal",
        tableId,
        columnIndex,
        totalFunction,
      }),
      dispatchCommand: (command) => this.dispatchTotalRowCommand(command),
    };
  }

  insertColumnsLeft(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.insertTableColumns(
        context.table.id,
        context.columnIndex,
        context.columnCount,
      ),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableColumns(table, context.columnIndex, context.columnCount);
    return true;
  }

  insertColumnsRight(): boolean {
    const context = this.getActiveTableColumnContext();
    if (!context) return false;

    const insertIndex = context.columnIndex + context.columnCount;
    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.insertTableColumns(
        context.table.id,
        insertIndex,
        context.columnCount,
      ),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableColumns(table, insertIndex, context.columnCount);
    return true;
  }

  insertRowsAbove(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.insertTableRows(context.table.id, context.rowIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableRows(table, context.bodyStartRow + context.rowIndex, context.rowCount);
    return true;
  }

  insertRowsBelow(): boolean {
    const context = this.getActiveTableBodyRowContext();
    if (!context) return false;

    const insertIndex = context.rowIndex + context.rowCount;
    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.insertTableRows(context.table.id, insertIndex, context.rowCount),
      (updated) => updated !== null,
    );
    if (!table) return false;

    this.selectTableRows(table, context.bodyStartRow + insertIndex, context.rowCount);
    return true;
  }

  remove(tableIdOrName: string): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.removeTable(tableIdOrName),
      (removed) => removed,
    );
  }

  removeDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null {
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeTableDuplicates(tableIdOrName, columnIndexes),
      (removed) => !!removed && removed.removedRowCount > 0,
    );
    if (!result || result.removedRowCount <= 0) return result;

    this.selectVisibleTable(result.table);
    return result;
  }

  rename(tableIdOrName: string, name: string): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.renameTable(tableIdOrName, name),
      (renamed) => renamed,
    );
  }

  resize(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null {
    const tableBounds = normalizeBounds(bounds);
    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.resizeTable(tableIdOrName, tableBounds),
      (resized) => resized !== null,
    );
    if (!table) return null;

    this.selectBounds(table.sheetId, tableBounds);
    return table;
  }

  setColumnTotal(
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): SpreadsheetTable | null {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setTableColumnTotal(tableIdOrName, columnIdOrIndex, totalFunction),
      (table) => table !== null,
    );
  }

  setStyleOptions(
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ): SpreadsheetTable | null {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setTableStyleOptions(tableIdOrName, options),
      (table) => table !== null,
    );
  }

  setTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setTableTotalRow(tableIdOrName, showTotals),
      (table) => table !== null,
    );
  }

  sortByColumns(
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null {
    const result = this.context.withDocumentHistoryResult(
      () => this.context.engine.sortTableByColumns(tableIdOrName, sortKeys),
      (sorted) => !!sorted && (sorted.rowOrderChanged || sorted.sortStateChanged),
    );
    if (!result) return null;

    this.selectVisibleTable(result.table);
    return result;
  }

  private tabWithinActiveTable(shift: boolean = false): boolean {
    const context = this.getActiveTableTabContext();
    if (!context) return false;

    const { table, tableBounds, dataBodyBounds } = context;
    const { activeCell } = this.context.getState().selection;

    if (shift) {
      const previousCol = this.findVisibleAxisIndexWithin(
        "column",
        activeCell.col - 1,
        -1,
        tableBounds.topLeft.col,
        tableBounds.bottomRight.col,
        table.sheetId,
      );
      if (previousCol !== null) {
        this.selectSingleCell({ row: activeCell.row, col: previousCol }, table.sheetId);
        return true;
      }

      const previousRow = this.findVisibleAxisIndexWithin(
        "row",
        activeCell.row - 1,
        -1,
        dataBodyBounds.topLeft.row,
        dataBodyBounds.bottomRight.row,
        table.sheetId,
      );
      if (previousRow !== null) {
        const lastVisibleCol = this.findVisibleAxisIndexWithin(
          "column",
          tableBounds.bottomRight.col,
          -1,
          tableBounds.topLeft.col,
          tableBounds.bottomRight.col,
          table.sheetId,
        );
        if (lastVisibleCol === null) return false;
        this.selectSingleCell({
          row: previousRow,
          col: lastVisibleCol,
        }, table.sheetId);
        return true;
      }

      return false;
    }

    const nextCol = this.findVisibleAxisIndexWithin(
      "column",
      activeCell.col + 1,
      1,
      tableBounds.topLeft.col,
      tableBounds.bottomRight.col,
      table.sheetId,
    );
    if (nextCol !== null) {
      this.selectSingleCell({ row: activeCell.row, col: nextCol }, table.sheetId);
      return true;
    }

    const nextRow = this.findVisibleAxisIndexWithin(
      "row",
      activeCell.row + 1,
      1,
      dataBodyBounds.topLeft.row,
      dataBodyBounds.bottomRight.row,
      table.sheetId,
    );
    if (nextRow !== null) {
      const firstVisibleCol = this.findVisibleAxisIndexWithin(
        "column",
        tableBounds.topLeft.col,
        1,
        tableBounds.topLeft.col,
        tableBounds.bottomRight.col,
        table.sheetId,
      );
      if (firstVisibleCol === null) return false;
      this.selectSingleCell({
        row: nextRow,
        col: firstVisibleCol,
      }, table.sheetId);
      return true;
    }

    const insertIndex = dataBodyBounds.bottomRight.row - dataBodyBounds.topLeft.row + 1;
    const updatedTable = this.context.withDocumentHistoryResult(
      () => this.context.engine.insertTableRows(table.id, insertIndex, 1),
      (updated) => updated !== null,
    );
    if (!updatedTable) return false;

    const nextDataBodyBounds = getSpreadsheetTableDataBodyBounds(updatedTable);
    if (!nextDataBodyBounds) return false;

    const nextTableBounds = getSpreadsheetTableBounds(updatedTable);
    const firstVisibleCol = this.findVisibleAxisIndexWithin(
      "column",
      nextTableBounds.topLeft.col,
      1,
      nextTableBounds.topLeft.col,
      nextTableBounds.bottomRight.col,
      updatedTable.sheetId,
    );
    if (firstVisibleCol === null) return false;

    this.selectSingleCell({
      row: nextDataBodyBounds.bottomRight.row,
      col: firstVisibleCol,
    }, updatedTable.sheetId);
    return true;
  }

  private createFromBounds(
    sheetId: string,
    bounds: RectBounds,
    options: CreateSpreadsheetTableOptions,
  ): SpreadsheetTable | null {
    const tableBounds = normalizeBounds(bounds);
    const table = this.context.withDocumentHistoryResult(
      () => this.context.engine.createTableFromRange(
        sheetId,
        tableBounds,
        options,
      ),
      (created) => created !== null,
    );
    if (!table) return null;

    this.selectBounds(sheetId, tableBounds);
    return table;
  }

  private findVisibleAxisIndexWithin(
    axis: "row" | "column",
    startIndex: number,
    direction: -1 | 1,
    minIndex: number,
    maxIndex: number,
    sheetId: string,
  ): number | null {
    const hiddenMap = this.getHiddenAxisMap(axis, sheetId);
    for (
      let index = startIndex;
      index >= minIndex && index <= maxIndex;
      index += direction
    ) {
      if (!hiddenMap[index]) return index;
    }

    return null;
  }

  private getActiveTableBodyRowContext(): ActiveTableBodyRowContext | null {
    const state = this.context.getState();
    if (state.editingCell || this.context.isFormulaMode() || state.selection.ranges.length !== 1) {
      return null;
    }

    const activeCell = state.selection.activeCell;
    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    const tables = Object.values(this.context.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      if (
        activeCell.row < tableBounds.topLeft.row
        || activeCell.row > tableBounds.bottomRight.row
        || activeCell.col < tableBounds.topLeft.col
        || activeCell.col > tableBounds.bottomRight.col
      ) {
        continue;
      }

      const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!dataBodyBounds) continue;
      if (
        activeCell.row < dataBodyBounds.topLeft.row
        || activeCell.row > dataBodyBounds.bottomRight.row
      ) {
        continue;
      }

      const clippedStartRow = Math.max(selectionBounds.topLeft.row, dataBodyBounds.topLeft.row);
      const clippedEndRow = Math.min(selectionBounds.bottomRight.row, dataBodyBounds.bottomRight.row);
      if (clippedStartRow > clippedEndRow) continue;

      return {
        table,
        bodyStartRow: dataBodyBounds.topLeft.row,
        rowIndex: clippedStartRow - dataBodyBounds.topLeft.row,
        rowCount: clippedEndRow - clippedStartRow + 1,
      };
    }

    return null;
  }

  private getActiveTableColumnContext(): ActiveTableColumnContext | null {
    const state = this.context.getState();
    if (state.editingCell || this.context.isFormulaMode() || state.selection.ranges.length !== 1) {
      return null;
    }

    const activeCell = state.selection.activeCell;
    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    const tables = Object.values(this.context.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      const visibleBounds = getSpreadsheetTableVisibleBounds(table);
      if (!visibleBounds || !isCoordInBounds(visibleBounds, activeCell)) continue;

      const clippedStartCol = Math.max(selectionBounds.topLeft.col, tableBounds.topLeft.col);
      const clippedEndCol = Math.min(selectionBounds.bottomRight.col, tableBounds.bottomRight.col);
      if (clippedStartCol > clippedEndCol) continue;

      return {
        table,
        columnIndex: clippedStartCol - tableBounds.topLeft.col,
        columnCount: clippedEndCol - clippedStartCol + 1,
      };
    }

    return null;
  }

  private getActiveTableTabContext(): ActiveTableTabContext | null {
    const state = this.context.getState();
    if (state.editingCell || this.context.isFormulaMode() || state.selection.ranges.length !== 1) {
      return null;
    }

    const selectionBounds = normalizeBounds(getSelectionBounds(state.selection));
    if (!isSingleCellBounds(selectionBounds)) return null;

    const activeCell = state.selection.activeCell;
    const tables = Object.values(this.context.engine.getState().tables);
    for (const table of tables) {
      if (table.sheetId !== state.activeSheetId) continue;

      const tableBounds = getSpreadsheetTableBounds(table);
      if (!isCoordInBounds(tableBounds, activeCell)) continue;

      const dataBodyBounds = getSpreadsheetTableDataBodyBounds(table);
      if (!dataBodyBounds || !isCoordInBounds(dataBodyBounds, activeCell)) continue;

      return { table, tableBounds, dataBodyBounds };
    }

    return null;
  }

  private getHiddenAxisMap(
    axis: "row" | "column",
    sheetId: string,
  ): Record<number, boolean> {
    if (axis === "row") {
      return this.context.engine.getEffectiveHiddenRows(sheetId);
    }
    return this.context.engine.getSheet(sheetId)?.hiddenColumns ?? {};
  }

  private selectBounds(sheetId: string, bounds: RectBounds): void {
    this.context.setSelectionFocus(bounds.topLeft, sheetId);
    this.context.setState({
      activeSheetId: sheetId,
      selection: this.context.buildSelectionState(bounds.topLeft, bounds.bottomRight, sheetId),
      ...this.context.resetEditingState(sheetId),
    });
  }

  private selectSingleCell(coord: CellCoord, sheetId: string): void {
    const activeCell = this.context.setSelectionFocus(coord, sheetId);
    this.context.setState({
      activeSheetId: sheetId,
      selection: this.context.buildSelectionState(activeCell, activeCell, sheetId),
      ...this.context.resetEditingState(sheetId),
    });
  }

  private selectTableColumns(
    table: SpreadsheetTable,
    startColumnIndex: number,
    columnCount: number,
  ): void {
    const bounds = getSpreadsheetTableBounds(table);
    const visibleBounds = getSpreadsheetTableVisibleBounds(table) ?? bounds;
    const startCol = bounds.topLeft.col + startColumnIndex;
    const endCol = Math.max(startCol, Math.min(startCol + columnCount - 1, bounds.bottomRight.col));
    const anchor = {
      row: visibleBounds.topLeft.row,
      col: startCol,
    };
    const extent = {
      row: visibleBounds.bottomRight.row,
      col: endCol,
    };
    this.context.setSelectionFocus(anchor, table.sheetId);
    this.context.setState({
      activeSheetId: table.sheetId,
      selection: this.context.buildSelectionState(anchor, extent, table.sheetId),
      ...this.context.resetEditingState(table.sheetId),
    });
  }

  private selectTableRows(table: SpreadsheetTable, startRow: number, rowCount: number): void {
    const bounds = getSpreadsheetTableBounds(table);
    const endRow = Math.max(startRow, Math.min(startRow + rowCount - 1, bounds.bottomRight.row));
    const anchor = {
      row: startRow,
      col: bounds.topLeft.col,
    };
    const extent = {
      row: endRow,
      col: bounds.bottomRight.col,
    };
    this.context.setSelectionFocus(anchor, table.sheetId);
    this.context.setState({
      activeSheetId: table.sheetId,
      selection: this.context.buildSelectionState(anchor, extent, table.sheetId),
      ...this.context.resetEditingState(table.sheetId),
    });
  }

  private selectVisibleTable(table: SpreadsheetTable): void {
    const bounds = getSpreadsheetTableVisibleBounds(table)
      ?? getSpreadsheetTableBounds(table);
    this.selectBounds(table.sheetId, bounds);
  }
}

export function findCurrentStructuredReferenceTable(
  tables: Record<string, SpreadsheetTable>,
  currentSheetId: string,
  currentCell: CellCoord | undefined,
): SpreadsheetTable | undefined {
  if (!currentCell) return undefined;

  return Object.values(tables).find((table) => {
    if (table.sheetId !== currentSheetId) return false;
    const visibleBounds = getSpreadsheetTableVisibleBounds(table);
    return !!visibleBounds && isCoordInBounds(visibleBounds, currentCell);
  });
}

export function isSpreadsheetCreateTableCommand(
  command: unknown,
): command is SpreadsheetCreateTableCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "createTableFromReference"
    && "reference" in command
    && typeof command.reference === "string"
    && "hasHeaders" in command
    && typeof command.hasHeaders === "boolean";
}

export function isSpreadsheetToolbarTableCommand(
  command: unknown,
): command is SpreadsheetToolbarTableCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "removeTable") {
    return "tableId" in command && typeof command.tableId === "string";
  }
  if (command.kind === "removeTableDuplicates") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "columnIndexes" in command
      && isSpreadsheetTableColumnIndexList(command.columnIndexes);
  }
  if (command.kind === "renameTable") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "name" in command
      && typeof command.name === "string";
  }
  if (command.kind === "setTableTotalRow") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "value" in command
      && typeof command.value === "boolean";
  }
  if (command.kind === "sortTableByColumns") {
    return "tableId" in command
      && typeof command.tableId === "string"
      && "sortKeys" in command
      && isSpreadsheetTableSortKeyList(command.sortKeys);
  }
  if (command.kind !== "setTableStyleOption") return false;
  if (!("tableId" in command) || typeof command.tableId !== "string") return false;
  if (!("value" in command) || typeof command.value !== "boolean") return false;
  if (!("option" in command)) return false;

  return command.option === "showHeaderRow"
    || command.option === "showFilterButtons"
    || command.option === "bandedRows"
    || command.option === "bandedColumns"
    || command.option === "firstColumn"
    || command.option === "lastColumn";
}

function formatAbsoluteCoordLabel(coord: CellCoord): string {
  return `$${colToLetter(coord.col)}$${coord.row + 1}`;
}

function formatAbsoluteRangeLabel(bounds: RectBounds): string {
  const normalized = normalizeBounds(bounds);
  const start = formatAbsoluteCoordLabel(normalized.topLeft);
  const end = formatAbsoluteCoordLabel(normalized.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function isSpreadsheetTableColumnIndexList(value: unknown): value is readonly number[] {
  return Array.isArray(value) && value.every((index) =>
    Number.isInteger(index) && index >= 0
  );
}

function isSpreadsheetTableSortKeyList(
  value: unknown,
): value is readonly SpreadsheetTableSortKey[] {
  return Array.isArray(value) && value.every((sortKey) => (
    !!sortKey
    && typeof sortKey === "object"
    && "columnIndex" in sortKey
    && Number.isInteger(sortKey.columnIndex)
    && sortKey.columnIndex >= 0
    && "order" in sortKey
    && (sortKey.order === "asc" || sortKey.order === "desc")
  ));
}

function stripFormulaPrefix(input: string): string {
  return input.trim().replace(/^=/, "").trim();
}
