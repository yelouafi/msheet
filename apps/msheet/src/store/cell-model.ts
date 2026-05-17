import type { CellData, Worksheet } from "@msheet/session";
import type { SpreadsheetSettings } from "./spreadsheet-runtime";
import { engine, session } from "./spreadsheet-runtime";

export function setCellInput(row: number, col: number, input: string): void {
  engine.setCellInput(session.getState().activeSheetId, row, col, input);
  session.dismissClipboardOverlay();
}

export function setDateOrderPreference(
  value: SpreadsheetSettings["dateOrderPreference"],
): void {
  engine.setDateOrderPreference(value);
  session.dismissClipboardOverlay();
}

export function getActiveSheet(): Worksheet {
  return session.getActiveSheet();
}

export function getCellData(
  sheetId: string,
  row: number,
  col: number,
): CellData | undefined {
  return session.getCellData(sheetId, row, col);
}
