import type { MergeSelectionMode } from "@msheet/session";
import { session } from "./spreadsheet-runtime";

function mergeSelection(mode?: MergeSelectionMode): boolean {
  const merged = session.mergeSelection(mode);
  session.dismissClipboardOverlay();
  return merged;
}

export function mergeSelectedCells(): boolean {
  return mergeSelection();
}

export function mergeSelectedCellsHorizontally(): boolean {
  return mergeSelection("horizontal");
}

export function mergeSelectedCellsVertically(): boolean {
  return mergeSelection("vertical");
}

export function splitSelectedCells(): boolean {
  const split = session.splitSelection();
  session.dismissClipboardOverlay();
  return split;
}
