import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  WorkbookCellDeleteShift,
  WorkbookCellInsertShift,
} from "@msheet/workbook";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetStructuralCommand =
  | { kind: "deleteCells"; shift: WorkbookCellDeleteShift }
  | { kind: "insertCells"; shift: WorkbookCellInsertShift };

export interface SpreadsheetCellShiftOptionReadModel<TCommand extends SpreadsheetStructuralCommand> {
  command: TCommand;
  enabled: boolean;
  shift: TCommand extends { shift: infer TShift } ? TShift : never;
}

export interface SpreadsheetCellShiftReadModel {
  deleteEnabled: boolean;
  deleteOptions: readonly SpreadsheetCellShiftOptionReadModel<
    Extract<SpreadsheetStructuralCommand, { kind: "deleteCells" }>
  >[];
  insertEnabled: boolean;
  insertOptions: readonly SpreadsheetCellShiftOptionReadModel<
    Extract<SpreadsheetStructuralCommand, { kind: "insertCells" }>
  >[];
}

export interface StructuralSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface StructuralSessionContext
  extends Pick<
    SessionKernel<StructuralSessionState, never>,
    | "dismissClipboardOverlay"
    | "engine"
    | "getState"
    | "withDocumentHistoryResult"
  > {}

export interface SpreadsheetStructuralSessionApi {
  deleteCells(shift: WorkbookCellDeleteShift): boolean;
  dispatch(command: unknown): boolean;
  execute(command: SpreadsheetStructuralCommand): boolean;
  getCellShiftReadModel(): SpreadsheetCellShiftReadModel;
  insertCells(shift: WorkbookCellInsertShift): boolean;
}

export class StructuralSessionFacet implements SpreadsheetStructuralSessionApi {
  constructor(private readonly context: StructuralSessionContext) {}

  deleteCells(shift: WorkbookCellDeleteShift): boolean {
    return this.executeCellShift({ kind: "deleteCells", shift });
  }

  execute(command: SpreadsheetStructuralCommand): boolean {
    switch (command.kind) {
      case "deleteCells":
        return this.deleteCells(command.shift);
      case "insertCells":
        return this.insertCells(command.shift);
    }
  }

  dispatch(command: unknown): boolean {
    const commandSnapshot = snapshotSpreadsheetStructuralCommand(command);
    if (!commandSnapshot) return false;

    const handled = this.execute(commandSnapshot);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  getCellShiftReadModel(): SpreadsheetCellShiftReadModel {
    const state = this.context.getState();
    const range = getSelectedRange(state.selection);
    const baseEnabled = this.canRunSelectionStructuralCommand();
    const insertOptions = (["down", "right"] as const).map((shift) => ({
      command: { kind: "insertCells" as const, shift },
      enabled: baseEnabled && this.context.engine.canInsertCells(
        state.activeSheetId,
        range,
        shift,
      ),
      shift,
    }));
    const deleteOptions = (["up", "left"] as const).map((shift) => ({
      command: { kind: "deleteCells" as const, shift },
      enabled: baseEnabled && this.context.engine.canDeleteCells(
        state.activeSheetId,
        range,
        shift,
      ),
      shift,
    }));
    return {
      deleteEnabled: deleteOptions.some((option) => option.enabled),
      deleteOptions,
      insertEnabled: insertOptions.some((option) => option.enabled),
      insertOptions,
    };
  }

  insertCells(shift: WorkbookCellInsertShift): boolean {
    return this.executeCellShift({ kind: "insertCells", shift });
  }

  private canRunSelectionStructuralCommand(): boolean {
    const state = this.context.getState();
    return !state.editingCell
      && state.selection.ranges.length === 1;
  }

  private executeCellShift(
    command: Extract<SpreadsheetStructuralCommand, { kind: "deleteCells" | "insertCells" }>,
  ): boolean {
    const state = this.context.getState();
    if (
      state.editingCell
      || state.selection.ranges.length !== 1
    ) {
      return false;
    }
    const range = state.selection.ranges[0]!;
    let changed: boolean;
    if (command.kind === "insertCells") {
      changed = this.context.withDocumentHistoryResult(
        () => this.context.engine.insertCells(
          state.activeSheetId,
          range,
          command.shift,
        ),
        Boolean,
      );
    } else {
      const result = this.context.withDocumentHistoryResult(
        () => this.context.engine.deleteRangeCells({
          sheetId: state.activeSheetId,
          range,
          shift: command.shift,
        }),
        (deleteResult) => deleteResult.ok && deleteResult.changed,
      );
      changed = result.ok && result.changed;
    }
    if (changed) this.context.dismissClipboardOverlay();
    return changed;
  }
}

function getSelectedRange(selection: SelectionState): SelectionRange {
  return selection.ranges[0] ?? {
    start: { row: 0, col: 0 },
    end: { row: 0, col: 0 },
  };
}

function snapshotSpreadsheetStructuralCommand(
  command: unknown,
): SpreadsheetStructuralCommand | null {
  if (!command || typeof command !== "object") return null;
  const readable = command as Record<string, unknown>;

  try {
    const kind = readable.kind;
    switch (kind) {
      case "deleteCells": {
        const shift = readable.shift;
        return shift === "up" || shift === "left"
          ? { kind, shift }
          : null;
      }
      case "insertCells": {
        const shift = readable.shift;
        return shift === "down" || shift === "right"
          ? { kind, shift }
          : null;
      }
      default:
        return null;
    }
  } catch {
    return null;
  }
}
