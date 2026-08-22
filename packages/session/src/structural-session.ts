import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import { coordToLabel } from "@msheet/core/cell-address";
import type {
  WorkbookCellDeleteShift,
  WorkbookCellInsertShift,
} from "@msheet/workbook";
import * as structuralActions from "./structural-actions";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetStructuralCommand =
  | { kind: "deleteCells"; shift: WorkbookCellDeleteShift }
  | { kind: "deleteColumns" }
  | { kind: "deleteRows" }
  | { kind: "hideColumns" }
  | { kind: "hideRows" }
  | { kind: "groupColumns" }
  | { kind: "groupRows" }
  | { kind: "insertColumnsLeft" }
  | { kind: "insertColumnsRight" }
  | { kind: "insertCells"; shift: WorkbookCellInsertShift }
  | { kind: "insertRowsAbove" }
  | { kind: "insertRowsBelow" }
  | { col: number; kind: "setColumnWidth"; width: number }
  | { kind: "setRowHeight"; row: number; height: number }
  | {
      kind: "setOutlineGroupCollapsed";
      axis: "row" | "column";
      groupId: string;
      collapsed: boolean;
    }
  | {
      kind: "setOutlineLevel";
      axis: "row" | "column";
      level: number;
    }
  | { kind: "showHiddenColumns" }
  | { kind: "showHiddenRows" }
  | { kind: "ungroupColumns" }
  | { kind: "ungroupRows" };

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

export type SpreadsheetCellShiftDialogOptionId =
  | WorkbookCellDeleteShift
  | WorkbookCellInsertShift
  | "entireColumn"
  | "entireRow";

export type SpreadsheetInsertCellsDialogCommand = Extract<
  SpreadsheetStructuralCommand,
  { kind: "insertCells" | "insertColumnsLeft" | "insertRowsAbove" }
>;

export type SpreadsheetDeleteCellsDialogCommand = Extract<
  SpreadsheetStructuralCommand,
  { kind: "deleteCells" | "deleteColumns" | "deleteRows" }
>;

export interface SpreadsheetCellShiftDialogOptionReadModel<
  TCommand extends SpreadsheetStructuralCommand = SpreadsheetStructuralCommand,
> {
  command: TCommand;
  enabled: boolean;
  id: SpreadsheetCellShiftDialogOptionId;
}

export interface SpreadsheetCellShiftDialogReadModel<
  TMode extends "delete" | "insert" = "delete" | "insert",
> {
  defaultOptionId: SpreadsheetCellShiftDialogOptionId;
  enabled: boolean;
  mode: TMode;
  options: TMode extends "insert"
    ? readonly SpreadsheetCellShiftDialogOptionReadModel<SpreadsheetInsertCellsDialogCommand>[]
    : readonly SpreadsheetCellShiftDialogOptionReadModel<SpreadsheetDeleteCellsDialogCommand>[];
  range: SelectionRange;
  rangeLabel: string;
}

export interface StructuralSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
}

export interface StructuralSessionStatePatch {
  selection?: SelectionState;
}

export interface StructuralSessionContext
  extends Pick<
    SessionKernel<StructuralSessionState, StructuralSessionStatePatch>,
    | "dismissClipboardOverlay"
    | "engine"
    | "getState"
    | "setState"
    | "withDocumentHistory"
    | "withDocumentHistoryResult"
  > {
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
  isFormulaMode(): boolean;
  setSelectionFocus(coord: CellCoord): CellCoord;
}

export interface SpreadsheetStructuralSessionApi {
  deleteCells(shift: WorkbookCellDeleteShift): boolean;
  deleteColumns(): boolean;
  deleteRows(): boolean;
  dispatch(command: unknown): boolean;
  execute(command: SpreadsheetStructuralCommand): boolean;
  getCellShiftReadModel(): SpreadsheetCellShiftReadModel;
  getDeleteCellsDialogReadModel(): SpreadsheetCellShiftDialogReadModel<"delete">;
  getInsertCellsDialogReadModel(): SpreadsheetCellShiftDialogReadModel<"insert">;
  groupColumns(): boolean;
  groupRows(): boolean;
  hideColumns(): boolean;
  hideRows(): boolean;
  insertCells(shift: WorkbookCellInsertShift): boolean;
  insertColumnsLeft(): boolean;
  insertColumnsRight(): boolean;
  insertRowsAbove(): boolean;
  insertRowsBelow(): boolean;
  setColumnWidth(col: number, width: number): void;
  setRowHeight(row: number, height: number): void;
  showHiddenColumns(): boolean;
  showHiddenRows(): boolean;
  ungroupColumns(): boolean;
  ungroupRows(): boolean;
}

export class StructuralSessionFacet implements SpreadsheetStructuralSessionApi {
  constructor(private readonly context: StructuralSessionContext) {}

  deleteCells(shift: WorkbookCellDeleteShift): boolean {
    return this.executeCellShift({ kind: "deleteCells", shift });
  }

  deleteColumns(): boolean {
    return structuralActions.deleteColumns(this.getActionContext());
  }

  deleteRows(): boolean {
    return structuralActions.deleteRows(this.getActionContext());
  }

  execute(command: SpreadsheetStructuralCommand): boolean {
    switch (command.kind) {
      case "deleteCells":
        return this.deleteCells(command.shift);
      case "deleteColumns":
        return this.deleteColumns();
      case "deleteRows":
        return this.deleteRows();
      case "hideColumns":
        return this.hideColumns();
      case "hideRows":
        return this.hideRows();
      case "groupColumns":
        return this.groupColumns();
      case "groupRows":
        return this.groupRows();
      case "insertColumnsLeft":
        return this.insertColumnsLeft();
      case "insertColumnsRight":
        return this.insertColumnsRight();
      case "insertCells":
        return this.insertCells(command.shift);
      case "insertRowsAbove":
        return this.insertRowsAbove();
      case "insertRowsBelow":
        return this.insertRowsBelow();
      case "setColumnWidth":
        this.setColumnWidth(command.col, command.width);
        return true;
      case "setRowHeight":
        this.setRowHeight(command.row, command.height);
        return true;
      case "setOutlineGroupCollapsed":
        return structuralActions.setOutlineGroupCollapsed(
          this.getActionContext(),
          command.axis,
          command.groupId,
          command.collapsed,
        );
      case "setOutlineLevel":
        return structuralActions.setOutlineLevel(
          this.getActionContext(),
          command.axis,
          command.level,
        );
      case "showHiddenColumns":
        return this.showHiddenColumns();
      case "showHiddenRows":
        return this.showHiddenRows();
      case "ungroupColumns":
        return this.ungroupColumns();
      case "ungroupRows":
        return this.ungroupRows();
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

  hideColumns(): boolean {
    return structuralActions.hideColumns(this.getActionContext());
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

  getDeleteCellsDialogReadModel(): SpreadsheetCellShiftDialogReadModel<"delete"> {
    const state = this.context.getState();
    const range = getSelectedRange(state.selection);
    const bounds = normalizeBounds(range);
    const readModel = this.getCellShiftReadModel();
    const baseEnabled = this.canRunSelectionStructuralCommand();
    const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const shiftsByDirection = new Map(
      readModel.deleteOptions.map((option) => [option.shift, option] as const),
    );
    const options: SpreadsheetCellShiftDialogReadModel<"delete">["options"] = [
      { ...shiftsByDirection.get("left")!, id: "left" },
      { ...shiftsByDirection.get("up")!, id: "up" },
      {
        command: { kind: "deleteRows" },
        enabled: baseEnabled && this.context.engine.canDeleteRows(
          state.activeSheetId,
          bounds.topLeft.row,
          rowCount,
        ),
        id: "entireRow",
      },
      {
        command: { kind: "deleteColumns" },
        enabled: baseEnabled && this.context.engine.canDeleteColumns(
          state.activeSheetId,
          bounds.topLeft.col,
          columnCount,
        ),
        id: "entireColumn",
      },
    ];
    const preferredOptionId = getDefaultDeleteShift(range);
    return {
      defaultOptionId: getDefaultDialogOptionId(options, preferredOptionId),
      enabled: options.some((option) => option.enabled),
      mode: "delete",
      options,
      range,
      rangeLabel: formatRangeLabel(range),
    };
  }

  getInsertCellsDialogReadModel(): SpreadsheetCellShiftDialogReadModel<"insert"> {
    const state = this.context.getState();
    const range = getSelectedRange(state.selection);
    const bounds = normalizeBounds(range);
    const readModel = this.getCellShiftReadModel();
    const baseEnabled = this.canRunSelectionStructuralCommand();
    const rowCount = bounds.bottomRight.row - bounds.topLeft.row + 1;
    const columnCount = bounds.bottomRight.col - bounds.topLeft.col + 1;
    const shiftsByDirection = new Map(
      readModel.insertOptions.map((option) => [option.shift, option] as const),
    );
    const options: SpreadsheetCellShiftDialogReadModel<"insert">["options"] = [
      { ...shiftsByDirection.get("right")!, id: "right" },
      { ...shiftsByDirection.get("down")!, id: "down" },
      {
        command: { kind: "insertRowsAbove" },
        enabled: baseEnabled && this.context.engine.canInsertRows(
          state.activeSheetId,
          bounds.topLeft.row,
          rowCount,
        ),
        id: "entireRow",
      },
      {
        command: { kind: "insertColumnsLeft" },
        enabled: baseEnabled && this.context.engine.canInsertColumns(
          state.activeSheetId,
          bounds.topLeft.col,
          columnCount,
        ),
        id: "entireColumn",
      },
    ];
    const preferredOptionId = getDefaultInsertShift(range);
    return {
      defaultOptionId: getDefaultDialogOptionId(options, preferredOptionId),
      enabled: options.some((option) => option.enabled),
      mode: "insert",
      options,
      range,
      rangeLabel: formatRangeLabel(range),
    };
  }

  groupColumns(): boolean {
    return structuralActions.groupColumns(this.getActionContext());
  }

  groupRows(): boolean {
    return structuralActions.groupRows(this.getActionContext());
  }

  hideRows(): boolean {
    return structuralActions.hideRows(this.getActionContext());
  }

  insertColumnsLeft(): boolean {
    return structuralActions.insertColumnsLeft(this.getActionContext());
  }

  insertCells(shift: WorkbookCellInsertShift): boolean {
    return this.executeCellShift({ kind: "insertCells", shift });
  }

  insertColumnsRight(): boolean {
    return structuralActions.insertColumnsRight(this.getActionContext());
  }

  insertRowsAbove(): boolean {
    return structuralActions.insertRowsAbove(this.getActionContext());
  }

  insertRowsBelow(): boolean {
    return structuralActions.insertRowsBelow(this.getActionContext());
  }

  setColumnWidth(col: number, width: number): void {
    this.context.engine.setColumnWidth(this.context.getState().activeSheetId, col, width);
  }

  setRowHeight(row: number, height: number): void {
    this.context.engine.setRowHeight(this.context.getState().activeSheetId, row, height);
  }

  showHiddenColumns(): boolean {
    return structuralActions.showHiddenColumns(this.getActionContext());
  }

  showHiddenRows(): boolean {
    return structuralActions.showHiddenRows(this.getActionContext());
  }

  ungroupColumns(): boolean {
    return structuralActions.ungroupColumns(this.getActionContext());
  }

  ungroupRows(): boolean {
    return structuralActions.ungroupRows(this.getActionContext());
  }

  private getActionContext(): structuralActions.StructuralActionContext {
    const state = this.context.getState();
    return {
      engine: this.context.engine,
      activeSheetId: state.activeSheetId,
      selection: state.selection,
      blocked: !!state.editingCell || this.context.isFormulaMode(),
      withDocumentHistory: (action) => this.context.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.context.withDocumentHistoryResult(action, shouldRecord),
      setSelectionFocus: (coord) => this.context.setSelectionFocus(coord),
      setSelection: (selection) => this.context.setState({ selection }),
      buildSelectionState: (anchor, extent) =>
        this.context.buildSelectionState(anchor, extent),
    };
  }

  private canRunSelectionStructuralCommand(): boolean {
    const state = this.context.getState();
    return !state.editingCell
      && !this.context.isFormulaMode()
      && state.selection.ranges.length === 1;
  }

  private executeCellShift(
    command: Extract<SpreadsheetStructuralCommand, { kind: "deleteCells" | "insertCells" }>,
  ): boolean {
    const state = this.context.getState();
    if (
      state.editingCell
      || this.context.isFormulaMode()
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

function formatRangeLabel(range: SelectionRange): string {
  const bounds = normalizeBounds(range);
  const start = coordToLabel(bounds.topLeft);
  const end = coordToLabel(bounds.bottomRight);
  return start === end ? start : `${start}:${end}`;
}

function getDefaultInsertShift(range: SelectionRange): WorkbookCellInsertShift {
  const bounds = normalizeBounds(range);
  return bounds.bottomRight.col - bounds.topLeft.col
    > bounds.bottomRight.row - bounds.topLeft.row
    ? "down"
    : "right";
}

function getDefaultDeleteShift(range: SelectionRange): WorkbookCellDeleteShift {
  return getDefaultInsertShift(range) === "down" ? "up" : "left";
}

function getDefaultDialogOptionId(
  options: readonly SpreadsheetCellShiftDialogOptionReadModel[],
  preferredOptionId: WorkbookCellDeleteShift | WorkbookCellInsertShift,
): SpreadsheetCellShiftDialogOptionId {
  return options.find((option) => option.id === preferredOptionId && option.enabled)?.id
    ?? options.find((option) => option.enabled)?.id
    ?? preferredOptionId;
}

export function isSpreadsheetStructuralCommand(
  command: unknown,
): command is SpreadsheetStructuralCommand {
  return snapshotSpreadsheetStructuralCommand(command) !== null;
}

function snapshotSpreadsheetStructuralCommand(
  command: unknown,
): SpreadsheetStructuralCommand | null {
  if (!command || typeof command !== "object") return null;
  const readable = command as Record<string, unknown>;

  try {
    const kind = readable.kind;
    switch (kind) {
      case "deleteColumns":
      case "deleteRows":
      case "hideColumns":
      case "hideRows":
      case "groupColumns":
      case "groupRows":
      case "insertColumnsLeft":
      case "insertColumnsRight":
      case "insertRowsAbove":
      case "insertRowsBelow":
      case "showHiddenColumns":
      case "showHiddenRows":
      case "ungroupColumns":
      case "ungroupRows":
        return { kind };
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
      case "setColumnWidth": {
        const col = readable.col;
        const width = readable.width;
        return typeof col === "number" && typeof width === "number"
          ? { kind, col, width }
          : null;
      }
      case "setRowHeight": {
        const row = readable.row;
        const height = readable.height;
        return typeof row === "number" && typeof height === "number"
          ? { kind, row, height }
          : null;
      }
      case "setOutlineGroupCollapsed": {
        const axis = readable.axis;
        const groupId = readable.groupId;
        const collapsed = readable.collapsed;
        return (axis === "row" || axis === "column")
          && typeof groupId === "string"
          && typeof collapsed === "boolean"
          ? { kind, axis, groupId, collapsed }
          : null;
      }
      case "setOutlineLevel": {
        const axis = readable.axis;
        const level = readable.level;
        return (axis === "row" || axis === "column")
          && typeof level === "number"
          && Number.isInteger(level)
          && level > 0
          ? { kind, axis, level }
          : null;
      }
      default:
        return null;
    }
  } catch {
    return null;
  }
}
