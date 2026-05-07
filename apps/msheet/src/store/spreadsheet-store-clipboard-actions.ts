import type { SpreadsheetStore } from "./spreadsheet-store-types";
import { session } from "./spreadsheet-runtime";

type SpreadsheetStoreClipboardActions = Pick<
  SpreadsheetStore,
  | "copy"
  | "cut"
  | "paste"
  | "dismissClipboardOverlay"
  | "copySelectionAsTSV"
  | "getClipboardPayload"
  | "insertClipboardCells"
  | "pasteText"
  | "pasteClipboardPayload"
  | "pasteSpecial"
  | "undo"
  | "redo"
>;

interface SpreadsheetStoreClipboardActionDeps {
  hideClipboardOverlay: () => void;
  showClipboardOverlay: () => void;
}

export function createSpreadsheetStoreClipboardActions({
  hideClipboardOverlay,
  showClipboardOverlay,
}: SpreadsheetStoreClipboardActionDeps): SpreadsheetStoreClipboardActions {
  return {
    copy: () => {
      session.copy();
      showClipboardOverlay();
    },
    cut: () => {
      session.cut();
      showClipboardOverlay();
    },
    paste: () => {
      session.paste();
      hideClipboardOverlay();
    },
    dismissClipboardOverlay: () => hideClipboardOverlay(),
    copySelectionAsTSV: () => session.copySelectionAsTSV(),
    getClipboardPayload: () => session.getClipboardPayload(),
    pasteText: (text) => {
      session.pasteText(text);
      hideClipboardOverlay();
    },
    pasteClipboardPayload: (payload) => {
      session.pasteClipboardPayload(payload);
      hideClipboardOverlay();
    },
    insertClipboardCells: (shift) => {
      session.insertClipboardCells(shift);
      hideClipboardOverlay();
    },
    pasteSpecial: (mode) => {
      session.pasteSpecial(mode);
      hideClipboardOverlay();
    },
    undo: () => {
      session.undo();
      hideClipboardOverlay();
    },
    redo: () => {
      session.redo();
      hideClipboardOverlay();
    },
  };
}
