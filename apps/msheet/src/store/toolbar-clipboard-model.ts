import type { SpreadsheetPasteSpecialMode } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

export function pasteSpecial(mode: SpreadsheetPasteSpecialMode): void {
  session.pasteSpecial(mode);
}
