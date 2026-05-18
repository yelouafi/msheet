interface ClipboardWriteCommands {
  copy: () => void;
  cut: () => void;
  copySelectionAsTSV: () => string;
}

interface ClipboardReadCommands {
  clipboard: unknown;
  clipboardMode: "copy" | "cut" | null;
  paste: () => void;
  pasteText: (text: string) => void;
}

export function writeTextToBrowserClipboard(text: string): void {
  if (typeof navigator === "undefined" || !navigator.clipboard?.writeText) return;
  void navigator.clipboard.writeText(text).catch(() => {});
}

export function readTextFromBrowserClipboard(onText: (text: string) => void): void {
  if (typeof navigator === "undefined" || !navigator.clipboard?.readText) return;
  void navigator.clipboard.readText()
    .then((text) => {
      if (text !== "") {
        onText(text);
      }
    })
    .catch(() => {});
}

export function executeCopyCommand(commands: ClipboardWriteCommands): void {
  commands.copy();
  writeTextToBrowserClipboard(commands.copySelectionAsTSV());
}

export function executeCutCommand(commands: ClipboardWriteCommands): void {
  commands.cut();
  writeTextToBrowserClipboard(commands.copySelectionAsTSV());
}

export function executePasteCommand(commands: ClipboardReadCommands): void {
  if (commands.clipboard && commands.clipboardMode) {
    commands.paste();
    return;
  }
  readTextFromBrowserClipboard(commands.pasteText);
}
