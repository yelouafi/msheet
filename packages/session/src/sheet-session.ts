import type {
  CellCoord,
  SelectionState,
} from "@msheet/core/types";
import { renameSheetRefsInFormula } from "@msheet/formula-language";
import type {
  SpreadsheetDocumentState,
  SpreadsheetEngine,
  WorkbookReadView,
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
      kind: "hideSheet";
      sheetId: string;
    }
  | {
      kind: "unhideSheet";
      sheetId: string;
    }
  | {
      kind: "renameSheet";
      name: string;
      sheetId: string;
    }
  | {
      kind: "setSheetTabColor";
      color?: string;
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
  color?: string;
  id: string;
  name: string;
}

export interface SpreadsheetSheetTabsViewModel {
  activeSheetId: string;
  sheetTabs: SpreadsheetSheetTabViewModel[];
}

export interface SpreadsheetHiddenSheetReadModel {
  id: string;
  name: string;
}

export interface SpreadsheetSheetVisibilityReadModel {
  canHideSheet: boolean;
  hiddenSheets: SpreadsheetHiddenSheetReadModel[];
}

export interface SpreadsheetSheetTabColorReadModel {
  color?: string;
  sheetId: string;
  sheetName: string;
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
  getDocumentState(): WorkbookReadView<SpreadsheetDocumentState>;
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
  getTabColorModel(sheetId: string): SpreadsheetSheetTabColorReadModel | null;
  getVisibilityModel(): SpreadsheetSheetVisibilityReadModel;
  getMoveCopyModel(sheetId: string): SpreadsheetMoveCopySheetReadModel | null;
  addSheet(): string;
  duplicateSheet(sheetId: string, targetIndex?: number): string | null;
  hideSheet(sheetId: string): boolean;
  removeSheet(sheetId: string): boolean;
  renameSheet(sheetId: string, name: string): boolean;
  setSheetTabColor(sheetId: string, color?: string): boolean;
  moveSheet(sheetId: string, targetIndex: number): boolean;
  moveOrCopySheet(sheetId: string, targetIndex: number, copy: boolean): boolean;
  setActiveSheet(sheetId: string): boolean;
  unhideSheet(sheetId: string): boolean;
  execute(command: SpreadsheetSheetTabCommand): boolean;
  dispatch(command: unknown): boolean;
}

const FIRST_CELL: CellCoord = { row: 0, col: 0 };

export class SheetSessionFacet implements SpreadsheetSheetsSessionApi {
  constructor(private readonly context: SheetSessionContext) {}

  getTabsModel(): SpreadsheetSheetTabsViewModel {
    const { activeSheetId } = this.context.getState();
    const { sheetOrder, sheets } = this.context.getDocumentState();
    const visibleSheetIds = sheetOrder.filter(
      (id) => sheets[id]?.visibility !== "hidden",
    );

    return {
      activeSheetId,
      sheetTabs: visibleSheetIds.map((id) => ({
        ...(sheets[id]?.tabColor ? { color: sheets[id].tabColor } : {}),
        id,
        name: sheets[id]?.name ?? id,
      })),
    };
  }

  getTabColorModel(sheetId: string): SpreadsheetSheetTabColorReadModel | null {
    const sheet = this.context.getDocumentState().sheets[sheetId];
    if (!sheet) return null;
    return {
      color: sheet.tabColor,
      sheetId,
      sheetName: sheet.name,
    };
  }

  getVisibilityModel(): SpreadsheetSheetVisibilityReadModel {
    const { sheetOrder, sheets } = this.context.getDocumentState();
    const visibleSheetCount = sheetOrder.filter(
      (id) => sheets[id]?.visibility !== "hidden",
    ).length;
    return {
      canHideSheet: visibleSheetCount > 1,
      hiddenSheets: sheetOrder.flatMap((id) => (
        sheets[id]?.visibility === "hidden"
          ? [{ id, name: sheets[id]?.name ?? id }]
          : []
      )),
    };
  }

  getMoveCopyModel(sheetId: string): SpreadsheetMoveCopySheetReadModel | null {
    const document = this.context.getDocumentState();
    const sourceIndex = document.sheetOrder.indexOf(sheetId);
    const sheet = document.sheets[sheetId];
    if (!sheet || sourceIndex < 0 || sheet.visibility === "hidden") return null;
    const visibleSheetIds = document.sheetOrder.filter(
      (id) => document.sheets[id]?.visibility !== "hidden",
    );
    const visibleSourceIndex = visibleSheetIds.indexOf(sheetId);

    return {
      canMove: visibleSheetIds.length > 1,
      defaultTargetIndex: visibleSheetIds.length === 1
        ? document.sheetOrder.length
        : visibleSourceIndex === visibleSheetIds.length - 1
          ? 0
          : document.sheetOrder.length,
      positions: [
        ...visibleSheetIds.map((id) => ({
          beforeSheetId: id,
          beforeSheetName: document.sheets[id]?.name ?? id,
          targetIndex: document.sheetOrder.indexOf(id),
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
    if (this.context.engine.getSheetVisibility(sheetId) !== "visible") return null;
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
      document.sheetOrder.find((id) => (
        id !== sheetId && document.sheets[id]?.visibility !== "hidden"
      )) ?? state.activeSheetId;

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

  hideSheet(sheetId: string): boolean {
    const document = this.context.getDocumentState();
    const state = this.context.getState();
    const visibleSheetIds = document.sheetOrder.filter(
      (id) => document.sheets[id]?.visibility !== "hidden",
    );
    const sourceIndex = visibleSheetIds.indexOf(sheetId);
    if (sourceIndex < 0 || visibleSheetIds.length <= 1) return false;
    const fallbackSheetId = visibleSheetIds[sourceIndex + 1]
      ?? visibleSheetIds[sourceIndex - 1];
    if (!fallbackSheetId) return false;

    const hidden = this.context.withDocumentHistoryResult(
      () => this.context.engine.setSheetVisibility(sheetId, "hidden"),
    );
    if (!hidden) return false;

    if (state.activeSheetId === sheetId || state.editingSheetId === sheetId) {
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

  unhideSheet(sheetId: string): boolean {
    if (this.context.engine.getSheetVisibility(sheetId) !== "hidden") return false;
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setSheetVisibility(sheetId, "visible"),
    );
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

  setSheetTabColor(sheetId: string, color?: string): boolean {
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.setSheetTabColor(sheetId, color),
    );
  }

  moveSheet(sheetId: string, targetIndex: number): boolean {
    const document = this.context.getDocumentState();
    const visibleSheetIds = document.sheetOrder.filter(
      (id) => document.sheets[id]?.visibility !== "hidden",
    );
    const sourceIndex = visibleSheetIds.indexOf(sheetId);
    if (
      sourceIndex < 0
      || sourceIndex === targetIndex
      || !Number.isInteger(targetIndex)
      || targetIndex < 0
      || targetIndex >= visibleSheetIds.length
    ) {
      return false;
    }
    const remainingVisibleSheetIds = visibleSheetIds.filter((id) => id !== sheetId);
    const remainingSheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
    const beforeSheetId = remainingVisibleSheetIds[targetIndex];
    const documentTargetIndex = beforeSheetId
      ? remainingSheetOrder.indexOf(beforeSheetId)
      : remainingSheetOrder.length;
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.moveSheet(sheetId, documentTargetIndex),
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
      || document.sheets[sheetId]?.visibility === "hidden"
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
    const nextSheetOrder = document.sheetOrder.filter((id) => id !== sheetId);
    nextSheetOrder.splice(destinationIndex, 0, sheetId);
    const currentVisibleOrder = document.sheetOrder.filter(
      (id) => document.sheets[id]?.visibility !== "hidden",
    );
    const nextVisibleOrder = nextSheetOrder.filter(
      (id) => document.sheets[id]?.visibility !== "hidden",
    );
    if (nextVisibleOrder.every((id, index) => id === currentVisibleOrder[index])) {
      return false;
    }
    return this.context.withDocumentHistoryResult(
      () => this.context.engine.moveSheet(sheetId, destinationIndex),
    );
  }

  setActiveSheet(sheetId: string): boolean {
    if (this.context.engine.getSheetVisibility(sheetId) !== "visible") return false;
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
      case "hideSheet":
        return this.hideSheet(command.sheetId);
      case "unhideSheet":
        return this.unhideSheet(command.sheetId);
      case "renameSheet":
        return this.renameSheet(command.sheetId, command.name);
      case "setSheetTabColor":
        return this.setSheetTabColor(command.sheetId, command.color);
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
  if (
    command.kind === "removeSheet"
    || command.kind === "hideSheet"
    || command.kind === "unhideSheet"
    || command.kind === "setActiveSheet"
  ) {
    return "sheetId" in command && typeof command.sheetId === "string";
  }
  if (command.kind === "renameSheet") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && "name" in command
      && typeof command.name === "string";
  }
  if (command.kind === "setSheetTabColor") {
    return "sheetId" in command
      && typeof command.sheetId === "string"
      && (
        !("color" in command)
        || command.color === undefined
        || typeof command.color === "string"
      );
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
