import type {
  SessionState,
  SpreadsheetClipboardPayload,
  SpreadsheetPasteSpecialMode,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export interface ClipboardState {
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
}

export function copy(): void {
  session.copy();
}

export function cut(): void {
  session.cut();
}

export function paste(): void {
  session.paste();
}

export function pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
  session.pasteSpecial(mode);
}

export function copySelectionAsTSV(): string {
  return session.copySelectionAsTSV();
}

export function getClipboardState(): ClipboardState {
  const state = session.getState();
  return {
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
  };
}

export function getClipboardPayload(): SpreadsheetClipboardPayload | null {
  return session.getClipboardPayload();
}

export function pasteText(text: string): void {
  session.pasteText(text);
}
