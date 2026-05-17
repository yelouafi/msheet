import type { CellFormat } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function formatSelectedCells(format: Partial<CellFormat>): void {
  session.formatSelectedCells(format);
  session.dismissClipboardOverlay();
}
