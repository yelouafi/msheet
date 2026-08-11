import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import { renameSheetRefsInFormula } from "@msheet/formula-language";
import type {
  SpreadsheetDocumentState,
  SpreadsheetEngine,
} from "@msheet/workbook";

export type SpreadsheetSheetTabCommand =
  | {
      kind: "addSheet";
    }
  | {
      kind: "removeSheet";
      sheetId: string;
    }
  | {
      kind: "renameSheet";
      name: string;
      sheetId: string;
    }
  | {
      kind: "moveSheet";
      sheetId: string;
      targetIndex: number;
    }
  | {
      kind: "duplicateSheet";
      sheetId: string;
      targetIndex?: number;
    }
  | {
      kind: "moveOrCopySheet";
      copy: boolean;
      sheetId: string;
      targetIndex: number;
    }
  | {
      kind: "setActiveSheet";
      sheetId: string;
    };

export interface SpreadsheetSheetTabViewModel {
  id: string;
  name: string;
}

export interface SpreadsheetSheetTabsViewModel {
  activeSheetId: string;
  sheetTabs: SpreadsheetSheetTabViewModel[];
}

export interface SpreadsheetSheetPositionReadModel {
  beforeSheetId?: string;
  beforeSheetName?: string;
  targetIndex: number;
}

export interface SpreadsheetMoveCopySheetReadModel {
  canMove: boolean;
  defaultTargetIndex: number;
  positions: SpreadsheetSheetPositionReadModel[];
  sheetId: string;
  sheetName: string;
}

export interface SheetSessionState {
  activeSheetId: string;
  editingSheetId: string | null;
  editCursorPos: number;
  editorSelectionEnd: number;
  editorSelectionStart: number;
  editValue: string;
}

export interface SheetSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editCursorPos?: number;
  editorSelectionEnd?: number;
  editorSelectionStart?: number;
  editValue?: string;
  selection?: SelectionState;
}

export interface SheetSessionContext {
  readonly engine: SpreadsheetEngine;
  buildSelectionState(anchor: CellCoord, extent: CellCoord, sheetId: string): SelectionState;
  dismissClipboardOverlay(): void;
  getDocumentState(): SpreadsheetDocumentState;
  getState(): SheetSessionState;
  isFormulaMode(): boolean;
  resetEditingState(sheetId: string): SheetSessionStatePatch;
  setSelectionFocus(coord: CellCoord, sheetId: string): void;
  setState(partial: SheetSessionStatePatch): void;
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetSheetsSessionApi {
  getTabsModel(): SpreadsheetSheetTabsViewModel;
  getMoveCopyModel(sheetId: string): SpreadsheetMoveCopySheetReadModel | null;
  addSheet(): string;
  duplicateSheet(sheetId: string, targetIndex?: number): string | null;
  removeSheet(sheetId: string): boolean;
  renameSheet(sheetId: string, name: string): boolean;
  moveSheet(sheetId: string, targetIndex: number): boolean;
  moveOrCopySheet(sheetId: string, targetIndex: number, copy: boolean): boolean;
  setActiveSheet(sheetId: string): boolean;
  execute(command: SpreadsheetSheetTabCommand): boolean;
  dispatch(command: unknown): boolean;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

export class SheetSessionFacet implements SpreadsheetSheetsSessionApi {
  constructor(private readonly context: SheetSessionContext) {}

  getTabsModel(): SpreadsheetSheetTabsViewModel {
    const { activeSheetId } = this.context.getState();
    const { sheetOrder, sheets } = this.context.getDocumentState();

    return {
      activeSheetId,
      sheetTabs: sheetOrder.map((id) => ({
        id,
        name: sheets[id]?.name ?? id,
      })),
    };
  }

  getMoveCopyModel(sheetId: string): SpreadsheetMoveCopySheetReadModel | null {
    const document = this.context.getDocumentState();
    const sourceIndex = document.sheetOrder.indexOf(sheetId);
    const sheet = document.sheets[sheetId];
    if (!sheet || sourceIndex < 0) return null;

    return {
      canMove: document.sheetOrder.length > 1,
      defaultTargetIndex: document.sheetOrder.length === 1
        ? 1
        : sourceIndex === document.sheetOrder.length - 1
          ? 0
          : document.sheetOrder.length,
      positions: [
        ...document.sheetOrder.map((id, targetIndex) => ({
          beforeSheetId: id,
          beforeSheetName: document.sheets[id]?.name ?? id,
          targetIndex,
        })),
        { targetIndex: document.sheetOrder.length },
      ],
      sheetId,
      sheetName: sheet.name,
    };
  }

  addSheet(): string {
    const id = this.context.withDocumentHistoryResult(
      () => this.context.engine.addSheet(),
    );
    this.context.setSelectionFocus(FIRST_CELL, id);
    this.context.setState({
      activeSheetId: id,
      selection: this.context.buildSelectionState(FIRST_CELL, FIRST_CELL, id),
      ...this.context.resetEditingState(id),
    });
    return id;
  }

  duplicateSheet(sheetId: string, targetIndex?: number): string | null {
    const id = this.context.withDocumentHistoryResult(
      () => this.context.engine.duplicateSheet(sheetId, targetIndex),
      (result) => result !== null,
    );
    if (!id) return null;

    this.context.setSelectionFocus(FIRST_CELL, id);
    this.context.setState({
      activeSheetId: id,
      selection: this.context.buildSelectionState(FIRST_CELL, FIRST_CELL, id),
      ...this.context.resetEditingState(id),
    });
    return id;
  }

  removeSheet(sheetId: string): boolean {
    const document = this.context.getDocumentState();
    const state = this.context.getState();
    const fallbackSheetId =
      document.sheetOrder.find((id) => id !== sheetId) ?? state.activeSheetId;

    const removed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeSheet(sheetId),
    );
    if (!removed) return false;

    const nextState = this.context.getState();
    if (nextState.activeSheetId === sheetId || nextState.editingSheetId === sheetId) {
      this.context.setSelectionFocus(FIRST_CELL, fallbackSheetId);
      this.context.setState({
        activeSheetId: fallbackSheetId,
        selection: this.context.buildSelectionState(
          FIRST_CELL,
          FIRST_CELL,
          fallbackSheetId,
        ),
        ...this.context.resetEditingState(fallbackSheetId),
      });
    }
    return true;
  }

  renameSheet(sheetId: string, name: string): boolean {
    const sheet = this.context.engine.getSheet(sheetId);
    if (!sheet) return false;

    const previousName = sheet.name;
    const nextName = name.trim();
    const changed = this.context.withDocumentHistoryResult(
      () => this.context.engine.renameSheet(sheetId, name),
    );
    if (!changed || !nextName) return false;

    const state = this.context.getState();
    const nextEditValue = renameSheetRefsInFormula(
      state.editValue,
      previousName,
      nextName,
      {
        locale: this.context.engine.getLocale(),
        decimalSeparator: this.context.engine.getSettings().decimalSeparator,
      },
    );
    if (nextEditValue !== state.editValue) {
      this.context.setState({
        editValue: nextEditValue,
        editCursorPos: Math.min(state.editCursorPos, nextEditValue.length),
        editorSelectionStart: Math.min(
          state.editorSelectionStart,
          nextEditValue.length,
        ),
        editorSelectionEnd: Math.min(
          state.editorSelectionEnd,
          nextEditValue.length,
        ),
      });
    }
    return true;
  }

  moveSheet(sheetId: string, targetIndex: number): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.moveSheet(sheetId, targetIndex),
    );
  }

  moveOrCopySheet(
    sheetId: string,
    targetIndex: number,
    copy: boolean,
  ): boolean {
    const document = this.context.getDocumentState();
    const sourceIndex = document.sheetOrder.indexOf(sheetId);
    if (
      sourceIndex < 0
      || !Number.isInteger(targetIndex)
      || targetIndex < 0
      || targetIndex > document.sheetOrder.length
    ) {
      return false;
    }
    if (copy) return this.duplicateSheet(sheetId, targetIndex) !== null;

    const destinationIndex = targetIndex > sourceIndex
      ? targetIndex - 1
      : targetIndex;
    return this.moveSheet(sheetId, destinationIndex);
  }

  setActiveSheet(sheetId: string): boolean {
    if (!this.context.engine.getSheet(sheetId)) return false;
    if (this.context.isFormulaMode()) {
      this.context.setState({ activeSheetId: sheetId });
      return true;
    }

    this.context.setSelectionFocus(FIRST_CELL, sheetId);
    this.context.setState({
      activeSheetId: sheetId,
      selection: this.context.buildSelectionState(FIRST_CELL, FIRST_CELL, sheetId),
      ...this.context.resetEditingState(sheetId),
    });
    return true;
  }

  execute(command: SpreadsheetSheetTabCommand): boolean {
    switch (command.kind) {
      case "addSheet":
        this.addSheet();
        return true;
      case "removeSheet":
        return this.removeSheet(command.sheetId);
      case "renameSheet":
        return this.renameSheet(command.sheetId, command.name);
      case "moveSheet":
        return this.moveSheet(command.sheetId, command.targetIndex);
      case "duplicateSheet":
        return this.duplicateSheet(command.sheetId, command.targetIndex) !== null;
      case "moveOrCopySheet":
        return this.moveOrCopySheet(
          command.sheetId,
          command.targetIndex,
          command.copy,
        );
      case "setActiveSheet":
        return this.setActiveSheet(command.sheetId);
    }
  }

  dispatch(command: unknown): boolean {
    if (!isSpreadsheetSheetTabCommand(command)) return false;

    const handled = this.execute(command);
    if (handled && command.kind !== "setActiveSheet") {
      this.context.dismissClipboardOverlay();
    }
    return handled;
  }
}

export function isSpreadsheetSheetTabCommand(
  command: unknown,
): command is SpreadsheetSheetTabCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }

  if (command.kind === "addSheet") return true;
  if (command.kind === "removeSheet" || command.kind === "setActiveSheet") {
    return "sheetId" in command && typeof command.sheetId === "string";
  }
  if (command.kind === "renameSheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && "name" in command
      && typeof command.name === "string";
  }
  if (command.kind === "moveSheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && "targetIndex" in command
      && typeof command.targetIndex === "number"
      && Number.isInteger(command.targetIndex);
  }
  if (command.kind === "duplicateSheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && (
        !("targetIndex" in command)
        || command.targetIndex === undefined
        || (
          typeof command.targetIndex === "number"
          && Number.isInteger(command.targetIndex)
        )
      );
  }
  if (command.kind === "moveOrCopySheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && "targetIndex" in command
      && typeof command.targetIndex === "number"
      && Number.isInteger(command.targetIndex)
      && "copy" in command
      && typeof command.copy === "boolean";
  }
  return false;
}
