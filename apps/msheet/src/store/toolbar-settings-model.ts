import { session, type SpreadsheetSettings } from "./spreadsheet-runtime";

export function setSettings(settings: Partial<SpreadsheetSettings>): void {
  session.setSettings(settings);
  session.dismissClipboardOverlay();
}
