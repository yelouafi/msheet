import type {
  NamedRange,
  SpreadsheetGoToResult,
  SpreadsheetGoToSpecialKind,
  SpreadsheetGoToSpecialOptions,
} from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function getGoToNamedRangeNames(namedRanges: Record<string, NamedRange>): string[] {
  return Object.values(namedRanges)
    .map((namedRange) => namedRange.name)
    .sort((left, right) => left.localeCompare(right));
}

export function goTo(target: string): SpreadsheetGoToResult {
  const result = session.goTo(target);
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}

export function goToSpecial(
  kind: SpreadsheetGoToSpecialKind,
  options?: SpreadsheetGoToSpecialOptions,
): SpreadsheetGoToResult {
  const result = session.goToSpecial(kind, options);
  if (result.ok) {
    interaction.focusGrid();
    session.dismissClipboardOverlay();
  }
  return result;
}
