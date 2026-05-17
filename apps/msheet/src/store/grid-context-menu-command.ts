import {
  copySelectionAsTSV,
  getClipboardState,
  paste,
  pasteText,
} from "./clipboard-model";

export function getGridContextMenuClipboardText(): string {
  return copySelectionAsTSV();
}

export function getGridContextMenuClipboardState(): {
  clipboard: unknown;
  clipboardMode: "copy" | "cut" | null;
} {
  return getClipboardState();
}

export function pasteGridContextMenuInternalClipboard(): void {
  paste();
}

export function pasteGridContextMenuText(text: string): void {
  pasteText(text);
}
