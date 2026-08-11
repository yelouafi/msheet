import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import * as structuralActions from "./structural-actions";
import type { SessionKernel } from "./session-kernel";

export type SpreadsheetStructuralCommand =
  | { kind: "deleteColumns" }
  | { kind: "deleteRows" }
  | { kind: "hideColumns" }
  | { kind: "hideRows" }
  | { kind: "groupColumns" }
  | { kind: "groupRows" }
  | { kind: "insertColumnsLeft" }
  | { kind: "insertColumnsRight" }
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
  deleteColumns(): boolean;
  deleteRows(): boolean;
  dispatch(command: unknown): boolean;
  execute(command: SpreadsheetStructuralCommand): boolean;
  groupColumns(): boolean;
  groupRows(): boolean;
  hideColumns(): boolean;
  hideRows(): boolean;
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

  deleteColumns(): boolean {
    return structuralActions.deleteColumns(this.getActionContext());
  }

  deleteRows(): boolean {
    return structuralActions.deleteRows(this.getActionContext());
  }

  execute(command: SpreadsheetStructuralCommand): boolean {
    switch (command.kind) {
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
    if (!isSpreadsheetStructuralCommand(command)) return false;

    const handled = this.execute(command);
    if (handled) {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }

  hideColumns(): boolean {
    return structuralActions.hideColumns(this.getActionContext());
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
}

export function isSpreadsheetStructuralCommand(
  command: unknown,
): command is SpreadsheetStructuralCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  return command.kind === "deleteColumns"
    || command.kind === "deleteRows"
    || command.kind === "hideColumns"
    || command.kind === "hideRows"
    || command.kind === "groupColumns"
    || command.kind === "groupRows"
    || command.kind === "insertColumnsLeft"
    || command.kind === "insertColumnsRight"
    || command.kind === "insertRowsAbove"
    || command.kind === "insertRowsBelow"
    || (
      command.kind === "setColumnWidth"
      && "col" in command
      && typeof command.col === "number"
      && "width" in command
      && typeof command.width === "number"
    )
    || (
      command.kind === "setRowHeight"
      && "row" in command
      && typeof command.row === "number"
      && "height" in command
      && typeof command.height === "number"
    )
    || (
      command.kind === "setOutlineGroupCollapsed"
      && "axis" in command
      && (command.axis === "row" || command.axis === "column")
      && "groupId" in command
      && typeof command.groupId === "string"
      && "collapsed" in command
      && typeof command.collapsed === "boolean"
    )
    || (
      command.kind === "setOutlineLevel"
      && "axis" in command
      && (command.axis === "row" || command.axis === "column")
      && "level" in command
      && typeof command.level === "number"
      && Number.isInteger(command.level)
      && command.level > 0
    )
    || command.kind === "showHiddenColumns"
    || command.kind === "showHiddenRows"
    || command.kind === "ungroupColumns"
    || command.kind === "ungroupRows";
}
