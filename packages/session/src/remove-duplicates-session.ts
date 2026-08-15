import { normalizeBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { getSelectionBounds } from "@msheet/core/selection";
import {
  getSpreadsheetTableBounds,
  getSpreadsheetTableVisibleBounds,
} from "@msheet/core/tables";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
  SpreadsheetTable,
} from "@msheet/core/types";
import type {
  SpreadsheetEngine,
  SpreadsheetRangeRemoveDuplicatesResult,
} from "@msheet/workbook";
import type { SpreadsheetTableSessionApi } from "./table-session";

export interface SpreadsheetRemoveDuplicatesDialogInput {
  columnIndexes: readonly number[];
  hasHeaders: boolean;
}

export type SpreadsheetRemoveDuplicatesSource =
  | {
      kind: "range";
      range: SelectionRange;
      sheetId: string;
    }
  | {
      kind: "table";
      tableId: string;
    };

export interface SpreadsheetRemoveDuplicatesCommand {
  kind: "removeDuplicates";
  columnIndexes: readonly number[];
  hasHeaders: boolean;
  source: SpreadsheetRemoveDuplicatesSource;
}

export type SpreadsheetRemoveDuplicatesErrorCode =
  | "editing"
  | "invalidSelection"
  | "sourceTooLarge"
  | "noDataRows"
  | "noColumns"
  | "structuredRange";

export interface SpreadsheetRemoveDuplicatesColumnReadModel {
  columnIndex: number;
  columnLabel: string;
  name: string | null;
}

export interface SpreadsheetRemoveDuplicatesReadModel {
  enabled: boolean;
  errorCode: SpreadsheetRemoveDuplicatesErrorCode | null;
  sourceRangeLabel: string;
}

export interface SpreadsheetRemoveDuplicatesDialogReadModel
  extends SpreadsheetRemoveDuplicatesReadModel {
  canApply: boolean;
  columns: readonly SpreadsheetRemoveDuplicatesColumnReadModel[];
  command: SpreadsheetRemoveDuplicatesCommand | null;
  hasHeadersLocked: boolean;
  input: SpreadsheetRemoveDuplicatesDialogInput;
  sourceKind: SpreadsheetRemoveDuplicatesSource["kind"];
}

export interface SpreadsheetRemoveDuplicatesResult {
  code?: SpreadsheetRemoveDuplicatesErrorCode;
  ok: boolean;
  range?: SelectionRange;
  removedRowCount: number;
  uniqueRowCount: number;
}

export interface RemoveDuplicatesSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface RemoveDuplicatesSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  selection?: SelectionState;
}

export interface RemoveDuplicatesSessionContext {
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getState(): RemoveDuplicatesSessionState;
  resetEditingState(sheetId: string): RemoveDuplicatesSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): void;
  setState(partial: RemoveDuplicatesSessionStatePatch): void;
  tables: SpreadsheetTableSessionApi;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetRemoveDuplicatesSessionApi {
  createCommand(
    input: SpreadsheetRemoveDuplicatesDialogInput,
  ): SpreadsheetRemoveDuplicatesCommand | null;
  dispatch(command: unknown): SpreadsheetRemoveDuplicatesResult;
  execute(command: SpreadsheetRemoveDuplicatesCommand): SpreadsheetRemoveDuplicatesResult;
  getDialogReadModel(
    input?: Partial<SpreadsheetRemoveDuplicatesDialogInput>,
  ): SpreadsheetRemoveDuplicatesDialogReadModel;
  getReadModel(): SpreadsheetRemoveDuplicatesReadModel;
}

interface ResolvedRangeSource {
  exceededCellLimit?: boolean;
  kind: "range";
  range: SelectionRange;
  sheetId: string;
}

interface ResolvedTableSource {
  kind: "table";
  range: SelectionRange;
  table: SpreadsheetTable;
}

type ResolvedSource = ResolvedRangeSource | ResolvedTableSource;

const MAX_SOURCE_CELLS = 100_000;

function cloneRange(range: SelectionRange): SelectionRange {
  return {
    start: { ...range.start },
    end: { ...range.end },
  };
}

function boundsToRange(bounds: ReturnType<typeof normalizeBounds>): SelectionRange {
  return {
    start: { ...bounds.topLeft },
    end: { ...bounds.bottomRight },
  };
}

function formatRangeLabel(range: SelectionRange): string {
  const bounds = normalizeBounds(range);
  const start = `${colToLetter(bounds.topLeft.col)}${bounds.topLeft.row + 1}`;
  const end = `${colToLetter(bounds.bottomRight.col)}${bounds.bottomRight.row + 1}`;
  return start === end ? start : `${start}:${end}`;
}

function normalizeColumnIndexes(indexes: readonly number[], columnCount: number): number[] {
  return [...new Set(indexes)]
    .filter((index) => Number.isInteger(index) && index >= 0 && index < columnCount)
    .sort((left, right) => left - right);
}

function sourceCellCount(source: ResolvedSource): number {
  const bounds = normalizeBounds(source.range);
  return (bounds.bottomRight.row - bounds.topLeft.row + 1)
    * (bounds.bottomRight.col - bounds.topLeft.col + 1);
}

export class RemoveDuplicatesSessionFacet implements SpreadsheetRemoveDuplicatesSessionApi {
  constructor(private readonly context: RemoveDuplicatesSessionContext) {}

  getReadModel(): SpreadsheetRemoveDuplicatesReadModel {
    const source = this.resolveSource();
    const errorCode = this.getSourceError(source);
    return {
      enabled: errorCode === null,
      errorCode,
      sourceRangeLabel: source ? formatRangeLabel(source.range) : "",
    };
  }

  getDialogReadModel(
    partialInput?: Partial<SpreadsheetRemoveDuplicatesDialogInput>,
  ): SpreadsheetRemoveDuplicatesDialogReadModel {
    const source = this.resolveSource();
    const columnCount = source
      ? normalizeBounds(source.range).bottomRight.col
        - normalizeBounds(source.range).topLeft.col
        + 1
      : 0;
    const hasHeadersLocked = source?.kind === "table";
    const hasHeaders = hasHeadersLocked
      ? source.table.hasHeaders
      : partialInput?.hasHeaders ?? true;
    const columnIndexes = normalizeColumnIndexes(
      partialInput?.columnIndexes ?? Array.from({ length: columnCount }, (_, index) => index),
      columnCount,
    );
    const input = { columnIndexes, hasHeaders };
    const sourceError = this.getSourceError(source);
    const rangeBounds = source?.kind === "range" ? normalizeBounds(source.range) : null;
    const rangeError = rangeBounds && hasHeaders
      && rangeBounds.topLeft.row === rangeBounds.bottomRight.row
      ? "noDataRows"
      : source?.kind === "range" && columnIndexes.length > 0
        && !this.context.engine.canRemoveDuplicatesFromRange(
          source.sheetId,
          source.range,
          columnIndexes,
          { hasHeaders },
        )
        ? "structuredRange"
        : null;
    const errorCode = sourceError
      ?? (columnIndexes.length === 0 ? "noColumns" : null)
      ?? rangeError;
    const command = !errorCode && source ? this.createCommandForSource(source, input) : null;

    return {
      canApply: command !== null,
      columns: source ? this.createColumns(source, hasHeaders) : [],
      command,
      enabled: sourceError === null,
      errorCode,
      hasHeadersLocked,
      input,
      sourceKind: source?.kind ?? "range",
      sourceRangeLabel: source ? formatRangeLabel(source.range) : "",
    };
  }

  createCommand(
    input: SpreadsheetRemoveDuplicatesDialogInput,
  ): SpreadsheetRemoveDuplicatesCommand | null {
    const source = this.resolveSource();
    if (this.getSourceError(source) || !source) return null;
    const columnCount = normalizeBounds(source.range).bottomRight.col
      - normalizeBounds(source.range).topLeft.col
      + 1;
    const columnIndexes = normalizeColumnIndexes(input.columnIndexes, columnCount);
    if (columnIndexes.length === 0) return null;
    const normalizedInput = {
      columnIndexes,
      hasHeaders: source.kind === "table" ? source.table.hasHeaders : input.hasHeaders,
    };
    if (
      source.kind === "range"
      && !this.context.engine.canRemoveDuplicatesFromRange(
        source.sheetId,
        source.range,
        columnIndexes,
        { hasHeaders: normalizedInput.hasHeaders },
      )
    ) {
      return null;
    }
    return this.createCommandForSource(source, normalizedInput);
  }

  dispatch(command: unknown): SpreadsheetRemoveDuplicatesResult {
    if (!isSpreadsheetRemoveDuplicatesCommand(command)) {
      return this.failure("invalidSelection");
    }
    return this.execute(command);
  }

  execute(command: SpreadsheetRemoveDuplicatesCommand): SpreadsheetRemoveDuplicatesResult {
    if (this.context.getState().editingCell) return this.failure("editing");
    const indexes = normalizeColumnIndexes(
      command.columnIndexes,
      this.getCommandColumnCount(command),
    );
    if (indexes.length === 0) return this.failure("noColumns");

    if (command.source.kind === "table") {
      const table = this.context.engine.getTable(command.source.tableId);
      if (!table) return this.failure("structuredRange");
      const currentBounds = getSpreadsheetTableVisibleBounds(table)
        ?? getSpreadsheetTableBounds(table);
      if (sourceCellCount({
        kind: "table",
        range: boundsToRange(currentBounds),
        table,
      }) > MAX_SOURCE_CELLS) {
        return this.failure("sourceTooLarge");
      }
      const result = this.context.tables.removeDuplicates(command.source.tableId, indexes);
      if (!result) return this.failure("structuredRange");
      const range = getSpreadsheetTableVisibleBounds(result.table)
        ?? getSpreadsheetTableBounds(result.table);
      this.context.dismissClipboardOverlay();
      return {
        ok: true,
        range: boundsToRange(range),
        removedRowCount: result.removedRowCount,
        uniqueRowCount: result.uniqueRowCount,
      };
    }

    const rangeSource = command.source;
    const rangeBounds = normalizeBounds(rangeSource.range);
    if (command.hasHeaders && rangeBounds.topLeft.row === rangeBounds.bottomRight.row) {
      return this.failure("noDataRows");
    }
    if (sourceCellCount({
      kind: "range",
      range: rangeSource.range,
      sheetId: rangeSource.sheetId,
    }) > MAX_SOURCE_CELLS) {
      return this.failure("sourceTooLarge");
    }
    if (!this.context.engine.canRemoveDuplicatesFromRange(
      rangeSource.sheetId,
      rangeSource.range,
      indexes,
      { hasHeaders: command.hasHeaders },
    )) {
      return this.failure("structuredRange");
    }

    const result = this.context.withDocumentHistoryResult<SpreadsheetRangeRemoveDuplicatesResult | null>(
      () => this.context.engine.removeDuplicatesFromRange(
        rangeSource.sheetId,
        rangeSource.range,
        indexes,
        { hasHeaders: command.hasHeaders },
      ),
      (removed) => !!removed && removed.removedRowCount > 0,
    );
    if (!result) return this.failure("structuredRange");

    this.context.setSelectionFocus(result.range.start, rangeSource.sheetId);
    this.context.setState({
      activeSheetId: rangeSource.sheetId,
      selection: this.context.buildSelectionState(
        result.range.start,
        result.range.end,
        rangeSource.sheetId,
      ),
      ...this.context.resetEditingState(rangeSource.sheetId),
    });
    this.context.dismissClipboardOverlay();
    return {
      ok: true,
      range: cloneRange(result.range),
      removedRowCount: result.removedRowCount,
      uniqueRowCount: result.uniqueRowCount,
    };
  }

  private resolveSource(): ResolvedSource | null {
    const state = this.context.getState();
    const table = this.context.tables.getActiveTable();
    if (table) {
      const bounds = getSpreadsheetTableVisibleBounds(table)
        ?? getSpreadsheetTableBounds(table);
      return { kind: "table", range: boundsToRange(bounds), table };
    }
    if (state.selection.ranges.length !== 1) return null;

    let bounds = normalizeBounds(getSelectionBounds(state.selection));
    let exceededCellLimit = false;
    if (
      bounds.topLeft.row === bounds.bottomRight.row
      && bounds.topLeft.col === bounds.bottomRight.col
    ) {
      const currentRegion = this.context.engine.getCurrentRegionWithinCellLimit(
        state.activeSheetId,
        state.selection.activeCell,
        MAX_SOURCE_CELLS,
      );
      bounds = currentRegion.bounds ?? bounds;
      exceededCellLimit = currentRegion.exceededCellLimit;
    }
    return {
      exceededCellLimit,
      kind: "range",
      range: boundsToRange(bounds),
      sheetId: state.activeSheetId,
    };
  }

  private getSourceError(
    source: ResolvedSource | null,
  ): SpreadsheetRemoveDuplicatesErrorCode | null {
    if (this.context.getState().editingCell) return "editing";
    if (!source) return "invalidSelection";
    if (source.kind === "range" && source.exceededCellLimit) return "sourceTooLarge";
    if (sourceCellCount(source) > MAX_SOURCE_CELLS) return "sourceTooLarge";
    if (source.kind === "range") {
      const columnCount = normalizeBounds(source.range).bottomRight.col
        - normalizeBounds(source.range).topLeft.col
        + 1;
      const allColumns = Array.from({ length: columnCount }, (_, index) => index);
      if (!this.context.engine.canRemoveDuplicatesFromRange(
        source.sheetId,
        source.range,
        allColumns,
        { hasHeaders: false },
      )) {
        return "structuredRange";
      }
    }
    return null;
  }

  private createColumns(
    source: ResolvedSource,
    hasHeaders: boolean,
  ): SpreadsheetRemoveDuplicatesColumnReadModel[] {
    const bounds = normalizeBounds(source.range);
    if (source.kind === "table") {
      return source.table.columns.map((column, columnIndex) => ({
        columnIndex,
        columnLabel: colToLetter(bounds.topLeft.col + columnIndex),
        name: column.name,
      }));
    }

    return Array.from(
      { length: bounds.bottomRight.col - bounds.topLeft.col + 1 },
      (_, columnIndex) => {
        const col = bounds.topLeft.col + columnIndex;
        const header = hasHeaders
          ? this.context.engine.getCellData(source.sheetId, bounds.topLeft.row, col)?.input.trim()
          : "";
        return {
          columnIndex,
          columnLabel: colToLetter(col),
          name: header || null,
        };
      },
    );
  }

  private createCommandForSource(
    source: ResolvedSource,
    input: SpreadsheetRemoveDuplicatesDialogInput,
  ): SpreadsheetRemoveDuplicatesCommand {
    return {
      kind: "removeDuplicates",
      columnIndexes: [...input.columnIndexes],
      hasHeaders: input.hasHeaders,
      source: source.kind === "table"
        ? { kind: "table", tableId: source.table.id }
        : {
            kind: "range",
            range: cloneRange(source.range),
            sheetId: source.sheetId,
          },
    };
  }

  private getCommandColumnCount(command: SpreadsheetRemoveDuplicatesCommand): number {
    if (command.source.kind === "range") {
      const bounds = normalizeBounds(command.source.range);
      return bounds.bottomRight.col - bounds.topLeft.col + 1;
    }
    return this.context.engine.getTable(command.source.tableId)?.columns.length ?? 0;
  }

  private failure(code: SpreadsheetRemoveDuplicatesErrorCode): SpreadsheetRemoveDuplicatesResult {
    return {
      code,
      ok: false,
      removedRowCount: 0,
      uniqueRowCount: 0,
    };
  }
}

function isSpreadsheetRemoveDuplicatesCommand(
  command: unknown,
): command is SpreadsheetRemoveDuplicatesCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  if (command.kind !== "removeDuplicates") return false;
  if (!("columnIndexes" in command) || !Array.isArray(command.columnIndexes)) return false;
  if (!command.columnIndexes.every((index) => Number.isInteger(index))) return false;
  if (!("hasHeaders" in command) || typeof command.hasHeaders !== "boolean") return false;
  if (!("source" in command) || !command.source || typeof command.source !== "object") {
    return false;
  }
  if (!("kind" in command.source)) return false;
  if (command.source.kind === "table") {
    return "tableId" in command.source && typeof command.source.tableId === "string";
  }
  return command.source.kind === "range"
    && "sheetId" in command.source
    && typeof command.source.sheetId === "string"
    && "range" in command.source
    && !!command.source.range
    && typeof command.source.range === "object"
    && "start" in command.source.range
    && isCellCoord(command.source.range.start)
    && "end" in command.source.range
    && isCellCoord(command.source.range.end);
}

function isCellCoord(value: unknown): value is CellCoord {
  return !!value
    && typeof value === "object"
    && "row" in value
    && Number.isInteger(value.row)
    && "col" in value
    && Number.isInteger(value.col);
}
