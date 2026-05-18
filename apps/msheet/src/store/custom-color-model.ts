import { session } from "./spreadsheet-runtime";

export function rememberCustomColor(color: string): void {
  session.rememberCustomColor(color);
  session.dismissClipboardOverlay();
}
