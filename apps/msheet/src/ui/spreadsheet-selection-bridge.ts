import type { SelectionRange } from "./spreadsheet-ui-session";
import { getSpreadsheetSessionRuntimeBinding } from "../store/spreadsheet-session-runtime-binding";

export interface SpreadsheetSelectionSnapshot {
  ranges: SelectionRange[];
  sheetId: string;
}

export function captureSpreadsheetSelection(): SpreadsheetSelectionSnapshot {
  const state = getSpreadsheetSessionRuntimeBinding().session.getState();
  return {
    sheetId: state.activeSheetId,
    ranges: state.selection.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
    })),
  };
}

export function restoreSpreadsheetSelection(
  snapshot: SpreadsheetSelectionSnapshot,
): void {
  const session = getSpreadsheetSessionRuntimeBinding().session;
  if (session.getState().activeSheetId !== snapshot.sheetId) {
    session.sheets.setActiveSheet(snapshot.sheetId);
  }
  const [firstRange, ...additionalRanges] = snapshot.ranges;
  if (!firstRange) return;
  session.selection.setRange(firstRange.start, firstRange.end);
  for (const range of additionalRanges) {
    session.selection.addRange(range.start, range.end);
  }
}
