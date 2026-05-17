import type { SpreadsheetGoToResult } from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function getSelectionNameBoxLabel(): string {
  return session.getSelectionNameBoxLabel();
}

export function goToNameBoxTarget(target: string): SpreadsheetGoToResult {
  const result = session.goTo(target);
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}

export function defineNamedRange(name: string): boolean {
  const defined = session.defineNamedRange(name);
  if (defined) {
    session.dismissClipboardOverlay();
  }
  return defined;
}
