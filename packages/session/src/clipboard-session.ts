import type {
  SpreadsheetClipboard,
  SpreadsheetClipboardInsertShift,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
  SpreadsheetPasteSpecialOperation,
  SpreadsheetPasteSpecialOptions,
} from "./clipboard";
import {
  DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS,
  normalizeSpreadsheetPasteSpecialOptions,
  SPREADSHEET_CLIPBOARD_MIME,
} from "./clipboard";
import { coordToLabel } from "@msheet/core/cell-address";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type {
  CellWriteResult,
  DataValidationError,
  DataValidationWarning,
} from "@msheet/workbook";
import {
  copy as copySelectionToClipboard,
  copySelectionAsTSV as copySelectionAsTSVText,
  cut as cutSelectionToClipboard,
  getClipboardPayload,
  insertClipboardCells,
  paste as pasteInternalClipboard,
  pasteClipboardPayload,
  pastePreparedTextAsync,
  pasteSpecial as pasteClipboardSpecial,
  pasteText as pasteClipboardText,
  resolveClipboardPasteTargetBounds,
  type ClipboardActionContext,
  type SpreadsheetClipboardPasteResult,
  type SpreadsheetTextPasteResult,
} from "./clipboard-actions";
import type { SessionKernel } from "./session-kernel";
import type {
  TextPasteCommitScheduler,
  TextPastePreparationExecutor,
} from "./text-paste";

function formatCellRangeLabel(start: CellCoord, end: CellCoord): string {
  const startLabel = coordToLabel(start);
  const endLabel = coordToLabel(end);
  return startLabel === endLabel ? startLabel : `${startLabel}:${endLabel}`;
}

export interface SpreadsheetClipboardOverlayModel {
  hasClipboard: boolean;
  mode: "copy" | "cut" | null;
  visible: boolean;
}

export type SpreadsheetClipboardCommand =
  | {
      kind: "copy";
    }
  | {
      kind: "cut";
    }
  | {
      kind: "dismissOverlay";
    }
  | {
      kind: "insertCells";
      shift?: SpreadsheetClipboardInsertShift;
    }
  | {
      kind: "paste";
    }
  | {
      kind: "pastePayload";
      payload: SpreadsheetClipboardPayload;
    }
  | {
      kind: "pasteSpecial";
      mode: SpreadsheetPasteSpecialMode;
    }
  | {
      kind: "pasteSpecial";
      options: SpreadsheetPasteSpecialOptions;
    }
  | {
      kind: "pasteText";
      text: string;
    };

export interface ClipboardSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
  selection: SelectionState;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
}

export interface SpreadsheetPasteSpecialTypeOptionReadModel {
  enabled: boolean;
  mode: SpreadsheetPasteSpecialMode;
}

export interface SpreadsheetPasteSpecialOperationOptionReadModel {
  enabled: boolean;
  operation: SpreadsheetPasteSpecialOperation;
}

export interface SpreadsheetPasteSpecialDialogReadModel {
  command: Extract<SpreadsheetClipboardCommand, { kind: "pasteSpecial"; options: unknown }>;
  enabled: boolean;
  operationEnabled: boolean;
  operationOptions: readonly SpreadsheetPasteSpecialOperationOptionReadModel[];
  options: SpreadsheetPasteSpecialOptions;
  pasteTypeOptions: readonly SpreadsheetPasteSpecialTypeOptionReadModel[];
  skipBlanksEnabled: boolean;
  sourceRangeLabel: string;
  targetRangeLabel: string;
  transposeEnabled: boolean;
}

export interface ClipboardSessionStatePatch {
  selection?: SelectionState;
  clipboard?: SpreadsheetClipboard | null;
  clipboardMode?: "copy" | "cut" | null;
  clipboardOverlayVisible?: boolean;
}

export interface ClipboardSessionContext
  extends Pick<
    SessionKernel<ClipboardSessionState, ClipboardSessionStatePatch>,
    "engine" | "getState" | "setState" | "withDocumentHistory"
  > {
  withDocumentHistoryResult<T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
  withCellRangeHistoryResult<T>(
    sheetId: string,
    range: SelectionRange,
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ): T;
  textPastePreparationExecutor: TextPastePreparationExecutor;
  textPasteCommitScheduler: TextPasteCommitScheduler;
  setDataValidationFeedback(
    feedback: DataValidationError | DataValidationWarning | null,
  ): void;
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
  setSelectionFocus(coord: CellCoord): CellCoord;
}

export interface SpreadsheetClipboardSessionApi {
  getMimeType(): string;
  getOverlayModel(): SpreadsheetClipboardOverlayModel;
  getPasteSpecialDialogReadModel(
    draft?: Partial<SpreadsheetPasteSpecialOptions>,
  ): SpreadsheetPasteSpecialDialogReadModel;
  copy(): void;
  cut(): void;
  copySelectionAsTSV(): string;
  getPayload(): SpreadsheetClipboardPayload | null;
  dismissOverlay(): void;
  pasteText(text: string): CellWriteResult;
  pasteTextAsync(text: string): Promise<SpreadsheetTextPasteResult>;
  pastePayload(payload: SpreadsheetClipboardPayload): SpreadsheetClipboardPasteResult;
  paste(): SpreadsheetClipboardPasteResult;
  insertCells(shift?: SpreadsheetClipboardInsertShift): boolean;
  pasteSpecial(
    input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
  ): CellWriteResult;
  execute(command: SpreadsheetClipboardCommand): boolean;
}

export class ClipboardSessionFacet implements SpreadsheetClipboardSessionApi {
  constructor(private readonly context: ClipboardSessionContext) {}

  getMimeType(): string {
    return SPREADSHEET_CLIPBOARD_MIME;
  }

  getOverlayModel(): SpreadsheetClipboardOverlayModel {
    const state = this.context.getState();

    return {
      hasClipboard: state.clipboard !== null && state.clipboardMode !== null,
      mode: state.clipboardMode,
      visible: state.clipboardOverlayVisible,
    };
  }

  getPasteSpecialDialogReadModel(
    draft: Partial<SpreadsheetPasteSpecialOptions> = {},
  ): SpreadsheetPasteSpecialDialogReadModel {
    const state = this.context.getState();
    const clipboard = state.clipboard;
    const options = normalizeSpreadsheetPasteSpecialOptions({
      ...DEFAULT_SPREADSHEET_PASTE_SPECIAL_OPTIONS,
      ...draft,
    });
    const enabled = clipboard !== null
      && state.clipboardMode !== null
      && state.editingCell === null;
    const operationEnabled = enabled
      && (options.mode === "values" || options.mode === "formula");
    const pasteTypeOptions = ([
      "values",
      "formula",
      "formats",
      "validation",
      "column-width",
    ] as const).map((mode) => ({
      enabled: enabled && (
        mode !== "column-width"
        || Object.keys(clipboard?.columnWidths ?? {}).length > 0
      ),
      mode,
    }));
    const operationOptions = ([
      "none",
      "add",
      "subtract",
      "multiply",
      "divide",
    ] as const).map((operation) => ({
      enabled: operation === "none" ? enabled : operationEnabled,
      operation,
    }));
    const sourceRows = clipboard
      ? clipboard.bounds.bottomRight.row - clipboard.bounds.topLeft.row + 1
      : 1;
    const sourceCols = clipboard
      ? clipboard.bounds.bottomRight.col - clipboard.bounds.topLeft.col + 1
      : 1;
    const targetRows = options.transpose ? sourceCols : sourceRows;
    const targetCols = options.transpose ? sourceRows : sourceCols;
    const { rows: worksheetRows, cols: worksheetCols } = this.context.engine.getState().config;
    const targetBounds = resolveClipboardPasteTargetBounds({
      activeCell: state.selection.activeCell,
      selection: state.selection,
      clipboardMode: clipboard ? "copy" : null,
      mode: options.mode,
      pastedRows: targetRows,
      pastedCols: targetCols,
      worksheetRows,
      worksheetCols,
    });
    return {
      command: { kind: "pasteSpecial", options },
      enabled,
      operationEnabled,
      operationOptions,
      options,
      pasteTypeOptions,
      skipBlanksEnabled: enabled && options.mode !== "column-width",
      sourceRangeLabel: clipboard
        ? formatCellRangeLabel(clipboard.bounds.topLeft, clipboard.bounds.bottomRight)
        : "",
      targetRangeLabel: formatCellRangeLabel(targetBounds.topLeft, targetBounds.bottomRight),
      transposeEnabled: enabled && options.mode !== "column-width",
    };
  }

  copy(): void {
    copySelectionToClipboard(this.getActionContext());
  }

  cut(): void {
    cutSelectionToClipboard(this.getActionContext());
  }

  copySelectionAsTSV(): string {
    return copySelectionAsTSVText(this.getActionContext());
  }

  getPayload(): SpreadsheetClipboardPayload | null {
    return getClipboardPayload(this.getActionContext());
  }

  dismissOverlay(): void {
    this.context.setState({ clipboardOverlayVisible: false });
  }

  pasteText(text: string): CellWriteResult {
    const result = pasteClipboardText(this.getActionContext(), text);
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  async pasteTextAsync(text: string): Promise<SpreadsheetTextPasteResult> {
    const actionContext = this.getActionContext();
    const prepared = await this.context.textPastePreparationExecutor.prepare({
      settings: this.context.engine.getSettings(),
      text,
    });
    const result = await pastePreparedTextAsync(
      actionContext,
      prepared,
      this.context.textPasteCommitScheduler,
      () => (
        this.context.getState().activeSheetId === actionContext.activeSheetId
        && this.context.engine.getSheet(actionContext.activeSheetId) !== undefined
      ),
    );
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  pastePayload(payload: SpreadsheetClipboardPayload): SpreadsheetClipboardPasteResult {
    const result = pasteClipboardPayload(this.getActionContext(), payload);
    if (!result.ok && result.error.code === "invalidMoveInput") return result;
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  paste(): SpreadsheetClipboardPasteResult {
    const result = pasteInternalClipboard(this.getActionContext());
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  insertCells(shift: SpreadsheetClipboardInsertShift = "down"): boolean {
    const { inserted, writeResult } = insertClipboardCells(
      this.getActionContext(),
      shift,
    );
    if (writeResult) this.setDataValidationFeedback(writeResult);
    if (inserted) {
      this.dismissOverlay();
    }
    return inserted;
  }

  pasteSpecial(
    input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
  ): CellWriteResult {
    const result = pasteClipboardSpecial(this.getActionContext(), input);
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  execute(command: SpreadsheetClipboardCommand): boolean {
    switch (command.kind) {
      case "copy":
        this.copy();
        return true;
      case "cut":
        this.cut();
        return true;
      case "dismissOverlay":
        this.dismissOverlay();
        return true;
      case "insertCells":
        return this.insertCells(command.shift);
      case "paste":
        if (!this.getOverlayModel().hasClipboard) return false;
        this.paste();
        return true;
      case "pastePayload":
        this.pastePayload(command.payload);
        return true;
      case "pasteSpecial":
        if (!this.getPasteSpecialDialogReadModel().enabled) return false;
        this.pasteSpecial("options" in command ? command.options : command.mode);
        return true;
      case "pasteText":
        this.pasteText(command.text);
        return true;
    }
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

  private setDataValidationFeedback(result: SpreadsheetClipboardPasteResult): void {
    if (!result.ok) {
      this.context.setDataValidationFeedback(
        result.error.code === "dataValidation" ? result.error : null,
      );
      return;
    }
    const warning = result.warning ?? result.warnings?.[0] ?? null;
    this.context.setDataValidationFeedback(warning);
  }
}
