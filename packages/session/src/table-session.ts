import type { RectBounds } from "@msheet/core/bounds";
import type {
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

export interface TableSessionContext {
  canEditActiveTableColumns(): boolean;
  canEditActiveTableRows(): boolean;
  createTableFromCurrentRegion(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null;
  createTableFromReference(
    input: string,
    options?: CreateSpreadsheetTableOptions,
  ): SpreadsheetCreateTableResult;
  createTableFromSelection(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null;
  deleteTableColumns(): boolean;
  deleteTableRows(): boolean;
  dispatchCreateTableCommand(command: unknown): SpreadsheetCreateTableResult;
  dispatchStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null;
  dispatchToolbarCommand(command: unknown): boolean;
  dispatchTotalRowCommand(command: SpreadsheetTableTotalRowCommand): boolean;
  executeCreateTableCommand(command: SpreadsheetCreateTableCommand): SpreadsheetCreateTableResult;
  executeStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null;
  executeToolbarCommand(command: SpreadsheetToolbarTableCommand): boolean;
  executeTotalRowCommand(command: SpreadsheetTableTotalRowCommand): SpreadsheetTable | null;
  getActiveTable(): SpreadsheetTable | null;
  getCreateTableRangeLabel(): string;
  getTotalRowCommandModel(tableId: string, columnIndex: number): SpreadsheetTableTotalRowCommandModel;
  insertTableColumnsLeft(): boolean;
  insertTableColumnsRight(): boolean;
  insertTableRowsAbove(): boolean;
  insertTableRowsBelow(): boolean;
  isCreateTableCommand(command: unknown): command is SpreadsheetCreateTableCommand;
  isToolbarCommand(command: unknown): command is SpreadsheetToolbarTableCommand;
  removeTable(tableIdOrName: string): boolean;
  removeTableDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null;
  renameTable(tableIdOrName: string, name: string): boolean;
  resizeTable(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null;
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

export class TableSessionFacet implements SpreadsheetTableSessionApi {
  constructor(private readonly context: TableSessionContext) {}

  canEditActiveColumns(): boolean {
    return this.context.canEditActiveTableColumns();
  }

  canEditActiveRows(): boolean {
    return this.context.canEditActiveTableRows();
  }

  createFromCurrentRegion(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null {
    return this.context.createTableFromCurrentRegion(options);
  }

  createFromReference(
    input: string,
    options?: CreateSpreadsheetTableOptions,
  ): SpreadsheetCreateTableResult {
    return this.context.createTableFromReference(input, options);
  }

  createFromSelection(options?: CreateSpreadsheetTableOptions): SpreadsheetTable | null {
    return this.context.createTableFromSelection(options);
  }

  deleteColumns(): boolean {
    return this.context.deleteTableColumns();
  }

  deleteRows(): boolean {
    return this.context.deleteTableRows();
  }

  executeCreateCommand(command: SpreadsheetCreateTableCommand): SpreadsheetCreateTableResult {
    return this.context.executeCreateTableCommand(command);
  }

  dispatchCreateCommand(command: unknown): SpreadsheetCreateTableResult {
    return this.context.dispatchCreateTableCommand(command);
  }

  executeStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null {
    return this.context.executeStructureCommand(command);
  }

  dispatchStructureCommand(command: SpreadsheetTableStructureCommand): SpreadsheetTable | null {
    return this.context.dispatchStructureCommand(command);
  }

  executeToolbarCommand(command: SpreadsheetToolbarTableCommand): boolean {
    return this.context.executeToolbarCommand(command);
  }

  dispatchToolbarCommand(command: unknown): boolean {
    return this.context.dispatchToolbarCommand(command);
  }

  executeTotalRowCommand(command: SpreadsheetTableTotalRowCommand): SpreadsheetTable | null {
    return this.context.executeTotalRowCommand(command);
  }

  dispatchTotalRowCommand(command: SpreadsheetTableTotalRowCommand): boolean {
    return this.context.dispatchTotalRowCommand(command);
  }

  getActiveTable(): SpreadsheetTable | null {
    return this.context.getActiveTable();
  }

  getCreateRangeLabel(): string {
    return this.context.getCreateTableRangeLabel();
  }

  getTotalRowCommandModel(
    tableId: string,
    columnIndex: number,
  ): SpreadsheetTableTotalRowCommandModel {
    return this.context.getTotalRowCommandModel(tableId, columnIndex);
  }

  insertColumnsLeft(): boolean {
    return this.context.insertTableColumnsLeft();
  }

  insertColumnsRight(): boolean {
    return this.context.insertTableColumnsRight();
  }

  insertRowsAbove(): boolean {
    return this.context.insertTableRowsAbove();
  }

  insertRowsBelow(): boolean {
    return this.context.insertTableRowsBelow();
  }

  remove(tableIdOrName: string): boolean {
    return this.context.removeTable(tableIdOrName);
  }

  removeDuplicates(
    tableIdOrName: string,
    columnIndexes: readonly number[],
  ): SpreadsheetTableRemoveDuplicatesResult | null {
    return this.context.removeTableDuplicates(tableIdOrName, columnIndexes);
  }

  rename(tableIdOrName: string, name: string): boolean {
    return this.context.renameTable(tableIdOrName, name);
  }

  resize(tableIdOrName: string, bounds: RectBounds): SpreadsheetTable | null {
    return this.context.resizeTable(tableIdOrName, bounds);
  }

  setColumnTotal(
    tableIdOrName: string,
    columnIdOrIndex: string | number,
    totalFunction: SpreadsheetTableTotalFunction,
  ): SpreadsheetTable | null {
    return this.context.setColumnTotal(tableIdOrName, columnIdOrIndex, totalFunction);
  }

  setStyleOptions(
    tableIdOrName: string,
    options: Partial<SpreadsheetTableStyleOptions>,
  ): SpreadsheetTable | null {
    return this.context.setStyleOptions(tableIdOrName, options);
  }

  setTotalRow(tableIdOrName: string, showTotals: boolean): SpreadsheetTable | null {
    return this.context.setTotalRow(tableIdOrName, showTotals);
  }

  sortByColumns(
    tableIdOrName: string,
    sortKeys: readonly SpreadsheetTableSortKey[],
  ): SpreadsheetTableSortResult | null {
    return this.context.sortByColumns(tableIdOrName, sortKeys);
  }
}
