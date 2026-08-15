import { normalizeBounds } from "@msheet/core/bounds";
import { coalesceSelectionRanges } from "@msheet/core/selection";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  CellWriteResult,
  DataValidationWarning,
  SpreadsheetEngine,
  SpreadsheetTrimWhitespaceResult as WorkbookTrimWhitespaceResult,
} from "@msheet/workbook";

export interface SpreadsheetTrimWhitespaceCommand {
  kind: "trimWhitespace";
  ranges: readonly SelectionRange[];
  sheetId: string;
}

export type SpreadsheetTrimWhitespaceErrorCode =
  | "editing"
  | "invalidSelection"
  | "sourceTooLarge"
  | "structuredRange"
  | "writeRejected";

export interface SpreadsheetTrimWhitespaceReadModel {
  command: SpreadsheetTrimWhitespaceCommand | null;
  enabled: boolean;
  errorCode: Exclude<SpreadsheetTrimWhitespaceErrorCode, "writeRejected"> | null;
  selectedCellCount: number;
}

export interface SpreadsheetTrimWhitespaceResult {
  changedCellCount: number;
  code?: SpreadsheetTrimWhitespaceErrorCode;
  ok: boolean;
  scannedCellCount: number;
  writeResult?: CellWriteResult;
}

export interface TrimWhitespaceSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface TrimWhitespaceSessionContext {
  dismissClipboardOverlay(): void;
  engine: SpreadsheetEngine;
  getState(): TrimWhitespaceSessionState;
  setDataValidationFeedback(warning: DataValidationWarning | null): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetTrimWhitespaceSessionApi {
  createCommand(): SpreadsheetTrimWhitespaceCommand | null;
  dispatch(command: unknown): SpreadsheetTrimWhitespaceResult;
  execute(command: SpreadsheetTrimWhitespaceCommand): SpreadsheetTrimWhitespaceResult;
  getReadModel(): SpreadsheetTrimWhitespaceReadModel;
}

interface ResolvedSelection {
  cellCount: number;
  command: SpreadsheetTrimWhitespaceCommand | null;
  exceededCellLimit: boolean;
}

const MAX_SOURCE_CELLS = 100_000;

function cloneRange(range: SelectionRange): SelectionRange {
  return {
    start: { ...range.start },
    end: { ...range.end },
  };
}

function countRangeCells(range: SelectionRange): number {
  const bounds = normalizeBounds(range);
  return (bounds.bottomRight.row - bounds.topLeft.row + 1)
    * (bounds.bottomRight.col - bounds.topLeft.col + 1);
}

export class TrimWhitespaceSessionFacet implements SpreadsheetTrimWhitespaceSessionApi {
  constructor(private readonly context: TrimWhitespaceSessionContext) {}

  createCommand(): SpreadsheetTrimWhitespaceCommand | null {
    const resolved = this.resolveSelection();
    if (!resolved.command || this.getErrorCode(resolved)) return null;
    return resolved.command;
  }

  getReadModel(): SpreadsheetTrimWhitespaceReadModel {
    const resolved = this.resolveSelection();
    const errorCode = this.getErrorCode(resolved);
    return {
      command: errorCode ? null : resolved.command,
      enabled: errorCode === null,
      errorCode,
      selectedCellCount: resolved.cellCount,
    };
  }

  dispatch(command: unknown): SpreadsheetTrimWhitespaceResult {
    if (!isSpreadsheetTrimWhitespaceCommand(command)) {
      return this.failure("invalidSelection");
    }
    return this.execute(command);
  }

  execute(command: SpreadsheetTrimWhitespaceCommand): SpreadsheetTrimWhitespaceResult {
    if (this.context.getState().editingCell) return this.failure("editing");
    const ranges = coalesceSelectionRanges(command.ranges);
    if (ranges.length === 0) return this.failure("invalidSelection");
    const cellCount = ranges.reduce((total, range) => total + countRangeCells(range), 0);
    if (cellCount > MAX_SOURCE_CELLS) return this.failure("sourceTooLarge", cellCount);
    if (!this.context.engine.canTrimWhitespaceInRanges(command.sheetId, ranges)) {
      return this.failure("structuredRange", cellCount);
    }

    const result = this.context.withDocumentHistoryResult<WorkbookTrimWhitespaceResult | null>(
      () => this.context.engine.trimWhitespaceInRanges(command.sheetId, ranges),
      (commit) => !!commit && commit.ok && commit.changedCellCount > 0,
    );
    if (!result) return this.failure("structuredRange", cellCount);
    if (!result.ok) {
      this.context.setDataValidationFeedback(null);
      return {
        changedCellCount: 0,
        code: "writeRejected",
        ok: false,
        scannedCellCount: result.scannedCellCount,
        writeResult: result,
      };
    }

    this.context.setDataValidationFeedback(result.warning ?? result.warnings?.[0] ?? null);
    this.context.dismissClipboardOverlay();
    return {
      changedCellCount: result.changedCellCount,
      ok: true,
      scannedCellCount: result.scannedCellCount,
      writeResult: result,
    };
  }

  private resolveSelection(): ResolvedSelection {
    const state = this.context.getState();
    const ranges = coalesceSelectionRanges(state.selection.ranges);
    let cellCount = 0;
    let exceededCellLimit = false;
    for (const range of ranges) {
      cellCount += countRangeCells(range);
      if (cellCount > MAX_SOURCE_CELLS) {
        exceededCellLimit = true;
        break;
      }
    }
    return {
      cellCount,
      command: ranges.length === 0
        ? null
        : {
            kind: "trimWhitespace",
            ranges: ranges.map(cloneRange),
            sheetId: state.activeSheetId,
          },
      exceededCellLimit,
    };
  }

  private getErrorCode(
    resolved: ResolvedSelection,
  ): SpreadsheetTrimWhitespaceReadModel["errorCode"] {
    if (this.context.getState().editingCell) return "editing";
    if (!resolved.command) return "invalidSelection";
    if (resolved.exceededCellLimit) return "sourceTooLarge";
    return this.context.engine.canTrimWhitespaceInRanges(
      resolved.command.sheetId,
      resolved.command.ranges,
    )
      ? null
      : "structuredRange";
  }

  private failure(
    code: SpreadsheetTrimWhitespaceErrorCode,
    scannedCellCount = 0,
  ): SpreadsheetTrimWhitespaceResult {
    return {
      changedCellCount: 0,
      code,
      ok: false,
      scannedCellCount,
    };
  }
}

function isSpreadsheetTrimWhitespaceCommand(
  command: unknown,
): command is SpreadsheetTrimWhitespaceCommand {
  return !!command
    && typeof command === "object"
    && "kind" in command
    && command.kind === "trimWhitespace"
    && "sheetId" in command
    && typeof command.sheetId === "string"
    && "ranges" in command
    && Array.isArray(command.ranges)
    && command.ranges.every(isSelectionRange);
}

function isSelectionRange(value: unknown): value is SelectionRange {
  return !!value
    && typeof value === "object"
    && "start" in value
    && isCellCoord(value.start)
    && "end" in value
    && isCellCoord(value.end);
}

function isCellCoord(value: unknown): value is CellCoord {
  return !!value
    && typeof value === "object"
    && "row" in value
    && Number.isInteger(value.row)
    && "col" in value
    && Number.isInteger(value.col);
}
