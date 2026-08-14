import { coordToLabel } from "@msheet/core/cell-address";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type { CellWriteResult } from "@msheet/workbook";
import type { SpreadsheetClipboard } from "./clipboard";
import {
  captureSelectionFormatting,
  paintClipboardFormats,
  type ClipboardActionContext,
} from "./clipboard-actions";
import type { SessionKernel } from "./session-kernel";

function formatCellRangeLabel(start: CellCoord, end: CellCoord): string {
  const startLabel = coordToLabel(start);
  const endLabel = coordToLabel(end);
  return startLabel === endLabel ? startLabel : `${startLabel}:${endLabel}`;
}

export type SpreadsheetFormatPainterCommand =
  | { kind: "captureFormatPainter" }
  | { kind: "cancelFormatPainter" }
  | { kind: "paintFormats" };

export interface SpreadsheetFormatPainterReadModel {
  active: boolean;
  captureCommand: Extract<
    SpreadsheetFormatPainterCommand,
    { kind: "captureFormatPainter" }
  >;
  enabled: boolean;
  sourceRangeLabel: string;
}

export interface FormatPainterSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
  formatPainter: SpreadsheetClipboard | null;
}

export interface FormatPainterSessionStatePatch {
  selection?: SelectionState;
  clipboard?: SpreadsheetClipboard | null;
  clipboardMode?: "copy" | "cut" | null;
  clipboardOverlayVisible?: boolean;
  formatPainter?: SpreadsheetClipboard | null;
}

export interface FormatPainterSessionContext
  extends Pick<
    SessionKernel<FormatPainterSessionState, FormatPainterSessionStatePatch>,
    | "dismissClipboardOverlay"
    | "engine"
    | "getState"
    | "setState"
    | "withDocumentHistory"
    | "withDocumentHistoryResult"
  > {
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
  setSelectionFocus(coord: CellCoord): CellCoord;
  withCellRangeHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
}

export interface SpreadsheetFormatPainterSessionApi {
  getReadModel(): SpreadsheetFormatPainterReadModel;
  capture(): boolean;
  paint(): CellWriteResult;
  cancel(): boolean;
  execute(command: SpreadsheetFormatPainterCommand): boolean;
  dispatch(command: unknown): boolean;
}

export class FormatPainterSessionFacet
implements SpreadsheetFormatPainterSessionApi {
  constructor(private readonly context: FormatPainterSessionContext) {}

  getReadModel(): SpreadsheetFormatPainterReadModel {
    const state = this.context.getState();
    const formatting = state.formatPainter;
    return {
      active: formatting !== null,
      captureCommand: { kind: "captureFormatPainter" },
      enabled: state.editingCell === null
        && this.context.engine.getSheet(state.activeSheetId) !== undefined,
      sourceRangeLabel: formatting
        ? formatCellRangeLabel(
            formatting.bounds.topLeft,
            formatting.bounds.bottomRight,
          )
        : "",
    };
  }

  capture(): boolean {
    if (!this.getReadModel().enabled) return false;
    const formatting = captureSelectionFormatting(this.getActionContext());
    if (!formatting) return false;

    this.context.setState({ formatPainter: formatting });
    this.context.dismissClipboardOverlay();
    return true;
  }

  paint(): CellWriteResult {
    const formatting = this.context.getState().formatPainter;
    if (!formatting) return { ok: true };

    const result = paintClipboardFormats(this.getActionContext(), formatting);
    if (result.ok) this.context.setState({ formatPainter: null });
    return result;
  }

  cancel(): boolean {
    if (!this.context.getState().formatPainter) return false;
    this.context.setState({ formatPainter: null });
    return true;
  }

  execute(command: SpreadsheetFormatPainterCommand): boolean {
    switch (command.kind) {
      case "captureFormatPainter":
        return this.capture();
      case "cancelFormatPainter":
        return this.cancel();
      case "paintFormats":
        return this.paint().ok;
    }
  }

  dispatch(command: unknown): boolean {
    if (!isSpreadsheetFormatPainterCommand(command)) return false;
    return this.execute(command);
  }

  private getActionContext(): ClipboardActionContext {
    const state = this.context.getState();
    return {
      engine: this.context.engine,
      activeSheetId: state.activeSheetId,
      selection: state.selection,
      clipboard: state.clipboard,
      clipboardMode: state.clipboardMode,
      clipboardOverlayVisible: state.clipboardOverlayVisible,
      withDocumentHistory: (action) => this.context.withDocumentHistory(action),
      withDocumentHistoryResult: (action, shouldRecord) =>
        this.context.withDocumentHistoryResult(action, shouldRecord),
      withCellRangeHistoryResult: (sheetId, range, action, shouldRecord) =>
        this.context.withCellRangeHistoryResult(
          sheetId,
          range,
          action,
          shouldRecord,
        ),
      setSelectionFocus: (coord) => this.context.setSelectionFocus(coord),
      setState: (partial) => this.context.setState(partial),
      buildSelectionState: (anchor, extent) =>
        this.context.buildSelectionState(anchor, extent),
    };
  }
}

function isSpreadsheetFormatPainterCommand(
  command: unknown,
): command is SpreadsheetFormatPainterCommand {
  if (!command || typeof command !== "object" || !("kind" in command)) {
    return false;
  }
  return command.kind === "captureFormatPainter"
    || command.kind === "cancelFormatPainter"
    || command.kind === "paintFormats";
}
