import { engine, session, type SpreadsheetSettings } from "./spreadsheet-runtime";

export function setSettings(settings: Partial<SpreadsheetSettings>): void {
  engine.setSettings(settings);
  session.dismissClipboardOverlay();
}
