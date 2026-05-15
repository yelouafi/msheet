import { session } from "./spreadsheet-runtime";

export function getGridContextMenuClipboardText(): string {
  return session.copySelectionAsTSV();
}

export function getGridContextMenuClipboardState(): {
  clipboard: unknown;
  clipboardMode: "copy" | "cut" | null;
} {
  const state = session.getState();
  return {
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
  };
}

export function pasteGridContextMenuInternalClipboard(): void {
  session.paste();
}

export function pasteGridContextMenuText(text: string): void {
  session.pasteText(text);
}
