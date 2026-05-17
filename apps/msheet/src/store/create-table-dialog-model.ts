import type { SpreadsheetCreateTableResult } from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function getCreateTableRangeLabel(): string {
  return session.getCreateTableRangeLabel();
}

export function createTableFromReference(
  reference: string,
  hasHeaders: boolean,
): SpreadsheetCreateTableResult {
  const result = session.createTableFromReference(reference, { hasHeaders });
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}
