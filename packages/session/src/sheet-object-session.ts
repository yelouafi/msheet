import type {
  CellCoord,
  ChartDataSource,
  ChartSheetObjectSpec,
  ResolvedChartData,
  SelectionState,
  SheetObject,
  SheetObjectAnchor,
} from "@msheet/core/types";
import { getSelectionBounds } from "@msheet/core/selection";
import type { SheetObjectAnchorInput } from "@msheet/core/sheet-objects";
import type { SessionKernel } from "./session-kernel";

export interface SheetObjectSessionState {
  activeSheetId: string;
  selection: SelectionState;
  selectedSheetObjectId: string | null;
}

export interface SheetObjectSessionStatePatch {
  activeSheetId?: string;
  editingCell?: CellCoord | null;
  editingSheetId?: string | null;
  editValue?: string;
  editCursorPos?: number;
  editorSelectionStart?: number;
  editorSelectionEnd?: number;
  formulaAutocompleteIndex?: number;
  formulaRefAnchor?: CellCoord | null;
  formulaRefCurrent?: CellCoord | null;
  formulaRefInsertPos?: number;
  formulaRefLength?: number;
  formulaRefSheetId?: string | null;
  formulaSignatureOptionIndex?: number;
  selectedSheetObjectId?: string | null;
}

export interface SheetObjectSessionContext
  extends SessionKernel<SheetObjectSessionState, SheetObjectSessionStatePatch> {
  resetEditingState(sheetId: string): SheetObjectSessionStatePatch;
}

export interface SpreadsheetSheetObjectReadModel {
  activeSheetId: string;
  objects: readonly SheetObject[];
  resolvedChartDataByObjectId: Record<string, ResolvedChartData | null>;
  selectedObjectId: string | null;
}

export type SpreadsheetSheetObjectCommand =
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartSheetObject";
    }
  | {
      anchor?: SheetObjectAnchorInput;
      kind: "createChartFromSelection";
    }
  | {
      kind: "updateChartSpec";
      objectId: string;
      spec: ChartSheetObjectSpec;
    }
  | {
      kind: "updateChartSource";
      objectId: string;
      source?: ChartDataSource;
    }
  | {
      kind: "selectSheetObject";
      objectId: string | null;
    }
  | {
      anchor: SheetObjectAnchor | SheetObjectAnchorInput;
      kind: "updateSheetObjectAnchor";
      objectId: string;
    }
  | {
      deltaX: number;
      deltaY: number;
      kind: "moveSheetObject";
      objectId: string;
    }
  | {
      height: number;
      kind: "resizeSheetObject";
      objectId: string;
      width: number;
    }
  | {
      kind: "duplicateSheetObject";
      objectId: string;
    }
  | {
      kind: "deleteSheetObject";
      objectId: string;
    };

export interface SpreadsheetSheetObjectSessionApi {
  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null;
  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null;
  deleteObject(objectId: string): boolean;
  dispatchCommand(command: unknown): boolean;
  duplicateObject(objectId: string): SheetObject | null;
  getReadModel(): SpreadsheetSheetObjectReadModel;
  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null;
  resizeObject(objectId: string, width: number, height: number): SheetObject | null;
  selectObject(objectId: string | null): boolean;
  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null;
  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null;
  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null;
}

export class SheetObjectSessionFacet implements SpreadsheetSheetObjectSessionApi {
  constructor(private readonly context: SheetObjectSessionContext) {}

  getReadModel(): SpreadsheetSheetObjectReadModel {
    const state = this.context.getState();
    const objects = this.context.engine.getSheetObjects(state.activeSheetId);
    return {
      activeSheetId: state.activeSheetId,
      objects,
      resolvedChartDataByObjectId: Object.fromEntries(
        objects.map((object) => [
          object.id,
          object.kind === "chart"
            ? this.context.engine.getResolvedChartData(object.id)
            : null,
        ]),
      ),
      selectedObjectId: state.selectedSheetObjectId,
    };
  }

  createChartObject(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    const safeAnchor = anchor ?? {
      cell: { ...state.selection.activeCell },
      offsetX: 12,
      offsetY: 12,
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  createChartFromSelection(anchor?: SheetObjectAnchorInput): SheetObject | null {
    const state = this.context.getState();
    if (state.selection.ranges.length !== 1) return null;

    const bounds = getSelectionBounds(state.selection);
    const gridCols = this.context.engine.getState().config.cols;
    const safeAnchor = anchor ?? {
      cell: {
        row: bounds.topLeft.row,
        col: Math.min(Math.max(0, gridCols - 1), bounds.bottomRight.col + 1),
      },
      offsetX: 16,
      offsetY: 12,
    };
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.createChartSheetObject(state.activeSheetId, {
        anchor: safeAnchor,
        chart: {
          source: {
            kind: "range",
            sheetId: state.activeSheetId,
            range: {
              start: { ...bounds.topLeft },
              end: { ...bounds.bottomRight },
            },
            orientation: "columns",
          },
          type: "column",
        },
      }),
      (result) => result !== null,
    );
    if (!object) return null;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  selectObject(objectId: string | null): boolean {
    if (objectId === null) {
      if (this.context.getState().selectedSheetObjectId === null) return false;
      this.context.setState({ selectedSheetObjectId: null });
      return true;
    }

    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return false;

    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return true;
  }

  updateObjectAnchor(
    objectId: string,
    anchor: SheetObjectAnchor | SheetObjectAnchorInput,
  ): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateSheetObjectAnchor(objectId, anchor),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  moveObject(objectId: string, deltaX: number, deltaY: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      offsetX: object.anchor.offsetX + deltaX,
      offsetY: object.anchor.offsetY + deltaY,
    });
  }

  resizeObject(objectId: string, width: number, height: number): SheetObject | null {
    const object = this.context.engine.getSheetObject(objectId);
    if (!object) return null;
    return this.updateObjectAnchor(objectId, {
      ...object.anchor,
      width,
      height,
    });
  }

  updateChartSpec(objectId: string, spec: ChartSheetObjectSpec): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateChartSpec(objectId, spec),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  updateChartSource(objectId: string, source: ChartDataSource | undefined): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.updateChartSource(objectId, source),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      activeSheetId: object.sheetId,
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  duplicateObject(objectId: string): SheetObject | null {
    const object = this.context.withDocumentHistoryResult(
      () => this.context.engine.duplicateSheetObject(objectId),
      (result) => result !== null,
    );
    if (!object) return null;
    this.context.setState({
      ...this.context.resetEditingState(object.sheetId),
      selectedSheetObjectId: object.id,
    });
    return object;
  }

  deleteObject(objectId: string): boolean {
    const removed = this.context.withDocumentHistoryResult(
      () => this.context.engine.removeSheetObject(objectId),
      (result) => result,
    );
    if (!removed) return false;
    if (this.context.getState().selectedSheetObjectId === objectId) {
      this.context.setState({ selectedSheetObjectId: null });
    }
    return true;
  }

  dispatchCommand(command: unknown): boolean {
    if (!isSheetObjectCommand(command)) return false;

    switch (command.kind) {
      case "createChartSheetObject":
        return this.createChartObject(command.anchor) !== null;
      case "createChartFromSelection":
        return this.createChartFromSelection(command.anchor) !== null;
      case "updateChartSpec":
        return this.updateChartSpec(command.objectId, command.spec) !== null;
      case "updateChartSource":
        return this.updateChartSource(command.objectId, command.source) !== null;
      case "selectSheetObject":
        return this.selectObject(command.objectId);
      case "updateSheetObjectAnchor":
        return this.updateObjectAnchor(command.objectId, command.anchor) !== null;
      case "moveSheetObject":
        return this.moveObject(command.objectId, command.deltaX, command.deltaY) !== null;
      case "resizeSheetObject":
        return this.resizeObject(command.objectId, command.width, command.height) !== null;
      case "duplicateSheetObject":
        return this.duplicateObject(command.objectId) !== null;
      case "deleteSheetObject":
        return this.deleteObject(command.objectId);
    }
  }
}

function isSheetObjectCommand(command: unknown): command is SpreadsheetSheetObjectCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) return false;
  const kind = command.kind;
  return (
    kind === "createChartSheetObject"
    || kind === "createChartFromSelection"
    || kind === "updateChartSpec"
    || kind === "updateChartSource"
    || kind === "selectSheetObject"
    || kind === "updateSheetObjectAnchor"
    || kind === "moveSheetObject"
    || kind === "resizeSheetObject"
    || kind === "duplicateSheetObject"
    || kind === "deleteSheetObject"
  );
}
