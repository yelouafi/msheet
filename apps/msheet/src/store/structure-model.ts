import { session } from "./spreadsheet-runtime";

function dismissClipboardOverlayIfChanged(changed: boolean): boolean {
  if (changed) {
    session.dismissClipboardOverlay();
  }
  return changed;
}

export function setColumnWidth(col: number, width: number): void {
  session.setColumnWidth(col, width);
  session.dismissClipboardOverlay();
}

export function setRowHeight(row: number, height: number): void {
  session.setRowHeight(row, height);
  session.dismissClipboardOverlay();
}

export function hideRows(): boolean {
  return dismissClipboardOverlayIfChanged(session.hideRows());
}

export function hideColumns(): boolean {
  return dismissClipboardOverlayIfChanged(session.hideColumns());
}
