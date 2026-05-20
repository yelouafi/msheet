import type {
  SpreadsheetClipboardInsertShift,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
} from "./clipboard";
import {
  copy as copySelectionToClipboard,
  copySelectionAsTSV as copySelectionAsTSVText,
  cut as cutSelectionToClipboard,
  getClipboardPayload,
  insertClipboardCells,
  paste as pasteInternalClipboard,
  pasteClipboardPayload,
  pasteSpecial as pasteClipboardSpecial,
  pasteText as pasteClipboardText,
  type ClipboardActionContext,
} from "./clipboard-actions";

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

export interface ClipboardSessionContext {
  getActionContext(): ClipboardActionContext;
}

export interface SpreadsheetClipboardSessionApi {
  getOverlayModel(): SpreadsheetClipboardOverlayModel;
  copy(): void;
  cut(): void;
  copySelectionAsTSV(): string;
  getPayload(): SpreadsheetClipboardPayload | null;
  dismissOverlay(): void;
  pasteText(text: string): void;
  pastePayload(payload: SpreadsheetClipboardPayload): void;
  paste(): void;
  insertCells(shift?: SpreadsheetClipboardInsertShift): boolean;
  pasteSpecial(mode: SpreadsheetPasteSpecialMode): void;
  execute(command: SpreadsheetClipboardCommand): boolean;
}

export class ClipboardSessionFacet implements SpreadsheetClipboardSessionApi {
  constructor(private readonly context: ClipboardSessionContext) {}

  getOverlayModel(): SpreadsheetClipboardOverlayModel {
    const context = this.context.getActionContext();

    return {
      hasClipboard: context.clipboard !== null && context.clipboardMode !== null,
      mode: context.clipboardMode,
      visible: context.clipboardOverlayVisible,
    };
  }

  copy(): void {
    copySelectionToClipboard(this.context.getActionContext());
  }

  cut(): void {
    cutSelectionToClipboard(this.context.getActionContext());
  }

  copySelectionAsTSV(): string {
    return copySelectionAsTSVText(this.context.getActionContext());
  }

  getPayload(): SpreadsheetClipboardPayload | null {
    return getClipboardPayload(this.context.getActionContext());
  }

  dismissOverlay(): void {
    this.context.getActionContext().setState({ clipboardOverlayVisible: false });
  }

  pasteText(text: string): void {
    pasteClipboardText(this.context.getActionContext(), text);
    this.dismissOverlay();
  }

  pastePayload(payload: SpreadsheetClipboardPayload): void {
    pasteClipboardPayload(this.context.getActionContext(), payload);
    this.dismissOverlay();
  }

  paste(): void {
    pasteInternalClipboard(this.context.getActionContext());
    this.dismissOverlay();
  }

  insertCells(shift: SpreadsheetClipboardInsertShift = "down"): boolean {
    const inserted = insertClipboardCells(this.context.getActionContext(), shift);
    this.dismissOverlay();
    return inserted;
  }

  pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
    pasteClipboardSpecial(this.context.getActionContext(), mode);
    this.dismissOverlay();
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
}
