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

export function createSpreadsheetStoreClipboardActions(): SpreadsheetStoreClipboardActions {
  return {
    copy: () => session.copy(),
    cut: () => session.cut(),
    paste: () => session.paste(),
    dismissClipboardOverlay: () => session.dismissClipboardOverlay(),
    copySelectionAsTSV: () => session.copySelectionAsTSV(),
    getClipboardPayload: () => session.getClipboardPayload(),
    pasteText: (text) => session.pasteText(text),
    pasteClipboardPayload: (payload) => session.pasteClipboardPayload(payload),
    insertClipboardCells: (shift) => session.insertClipboardCells(shift),
    pasteSpecial: (mode) => session.pasteSpecial(mode),
    undo: () => session.undo(),
    redo: () => session.redo(),
  };
}
