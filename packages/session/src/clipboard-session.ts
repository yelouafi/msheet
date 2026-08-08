import type {
  SpreadsheetClipboard,
  SpreadsheetClipboardInsertShift,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
} from "./clipboard";
import { SPREADSHEET_CLIPBOARD_MIME } from "./clipboard";
import type {
  CellCoord,
  SelectionRange,
  SelectionState,
} from "@msheet/core/types";
import type { CellWriteResult, DataValidationWarning } from "@msheet/workbook";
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
  type ClipboardActionContext,
  type SpreadsheetTextPasteResult,
} from "./clipboard-actions";
import type { SessionKernel } from "./session-kernel";
import type {
  TextPasteCommitScheduler,
  TextPastePreparationExecutor,
} from "./text-paste";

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
      kind: "pasteText";
      text: string;
    };

export interface ClipboardSessionState {
  activeSheetId: string;
  selection: SelectionState;
  clipboard: SpreadsheetClipboard | null;
  clipboardMode: "copy" | "cut" | null;
  clipboardOverlayVisible: boolean;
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
  setDataValidationFeedback(warning: DataValidationWarning | null): void;
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
  setSelectionFocus(coord: CellCoord): CellCoord;
}

export interface SpreadsheetClipboardSessionApi {
  getMimeType(): string;
  getOverlayModel(): SpreadsheetClipboardOverlayModel;
  copy(): void;
  cut(): void;
  copySelectionAsTSV(): string;
  getPayload(): SpreadsheetClipboardPayload | null;
  dismissOverlay(): void;
  pasteText(text: string): CellWriteResult;
  pasteTextAsync(text: string): Promise<SpreadsheetTextPasteResult>;
  pastePayload(payload: SpreadsheetClipboardPayload): CellWriteResult;
  paste(): CellWriteResult;
  insertCells(shift?: SpreadsheetClipboardInsertShift): boolean;
  pasteSpecial(mode: SpreadsheetPasteSpecialMode): CellWriteResult;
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

  pastePayload(payload: SpreadsheetClipboardPayload): CellWriteResult {
    const result = pasteClipboardPayload(this.getActionContext(), payload);
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  paste(): CellWriteResult {
    const result = pasteInternalClipboard(this.getActionContext());
    this.setDataValidationFeedback(result);
    this.dismissOverlay();
    return result;
  }

  insertCells(shift: SpreadsheetClipboardInsertShift = "down"): boolean {
    const inserted = insertClipboardCells(this.getActionContext(), shift);
    this.dismissOverlay();
    return inserted;
  }

  pasteSpecial(mode: SpreadsheetPasteSpecialMode): CellWriteResult {
    const result = pasteClipboardSpecial(this.getActionContext(), mode);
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
        if (!this.getOverlayModel().hasClipboard) return false;
        this.pasteSpecial(command.mode);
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

  private setDataValidationFeedback(result: CellWriteResult): void {
    if (!result.ok) {
      this.context.setDataValidationFeedback(null);
      return;
    }
    const warning = result.warning ?? result.warnings?.[0] ?? null;
    this.context.setDataValidationFeedback(warning);
  }
}
