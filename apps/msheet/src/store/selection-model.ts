import type { CellCoord } from "@msheet/session";
import { interaction, session } from "./spreadsheet-runtime";

export function selectNamedRange(name: string): boolean {
  const selected = session.selectNamedRange(name);
  if (!selected) return false;
  interaction.focusGrid();
  session.dismissClipboardOverlay();
  return true;
}

export function setActiveCell(coord: CellCoord): void {
  session.setActiveCell(coord);
  interaction.focusGrid();
}

export function setSelection(anchor: CellCoord, extent: CellCoord): void {
  session.setSelection(anchor, extent);
}

export function addSelectionRange(anchor: CellCoord, extent?: CellCoord): void {
  session.addSelectionRange(anchor, extent);
}

export function extendSelection(extent: CellCoord): void {
  session.extendSelection(extent);
}

export function autofillSelectionTo(coord: CellCoord): void {
  session.autofillSelectionTo(coord);
  session.dismissClipboardOverlay();
}
