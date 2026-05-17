import { session } from "./spreadsheet-runtime";

export function clearSelectedCells(): void {
  session.clearSelection();
  session.dismissClipboardOverlay();
}

export function clearSelectedFormatting(): void {
  session.clearSelectedFormatting();
  session.dismissClipboardOverlay();
}

export function clearSelectedAll(): void {
  session.clearSelectedAll();
  session.dismissClipboardOverlay();
}
