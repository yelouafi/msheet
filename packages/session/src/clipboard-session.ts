import type {
  SpreadsheetClipboard,
  SpreadsheetClipboardInsertShift,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
  SpreadsheetPasteSpecialOptions,
} from "./clipboard";
import type {
  CellCoord,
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
  pasteSpecial as pasteClipboardSpecial,
  type ClipboardActionContext,
  type SpreadsheetClipboardPasteResult,
} from "./clipboard-actions";
import type { SessionKernel } from "./session-kernel";

export interface SpreadsheetClipboardOverlayModel {
  hasClipboard: boolean;
  mode: "copy" | "cut" | null;
  visible: boolean;
}

export interface ClipboardSessionState {
  activeSheetId: string;
  editingCell: CellCoord | null;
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
  setDataValidationFeedback(
    feedback: DataValidationError | DataValidationWarning | null,
  ): void;
  buildSelectionState(anchor: CellCoord, extent: CellCoord): SelectionState;
}

export interface SpreadsheetClipboardSessionApi {
  getOverlayModel(): SpreadsheetClipboardOverlayModel;
  copy(): void;
  cut(): void;
  copySelectionAsTSV(): string;
  getPayload(): SpreadsheetClipboardPayload | null;
  dismissOverlay(): void;
  pastePayload(payload: SpreadsheetClipboardPayload): SpreadsheetClipboardPasteResult;
  paste(): SpreadsheetClipboardPasteResult;
  insertCells(shift?: SpreadsheetClipboardInsertShift): boolean;
  pasteSpecial(
    input: SpreadsheetPasteSpecialMode | SpreadsheetPasteSpecialOptions,
  ): CellWriteResult;
}

export class ClipboardSessionFacet implements SpreadsheetClipboardSessionApi {
  constructor(private readonly context: ClipboardSessionContext) {}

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
