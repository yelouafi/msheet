import { session } from "./spreadsheet-runtime";

export function addSheet(): void {
  session.addSheet();
  session.dismissClipboardOverlay();
}

export function removeSheet(sheetId: string): void {
  session.removeSheet(sheetId);
  session.dismissClipboardOverlay();
}

export function renameSheet(sheetId: string, name: string): void {
  session.renameSheet(sheetId, name);
  session.dismissClipboardOverlay();
}

export function setActiveSheet(sheetId: string): void {
  session.setActiveSheet(sheetId);
}
