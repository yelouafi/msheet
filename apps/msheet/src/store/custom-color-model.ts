import { engine, session } from "./spreadsheet-runtime";

export function rememberCustomColor(color: string): void {
  engine.rememberCustomColor(color);
  session.dismissClipboardOverlay();
}
