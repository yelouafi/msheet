import { session } from "./spreadsheet-runtime";

function dismissClipboardOverlayIfChanged(changed: boolean): boolean {
  if (changed) {
    session.dismissClipboardOverlay();
  }
  return changed;
}

export function freezeTopRow(): boolean {
  return dismissClipboardOverlayIfChanged(session.freezeTopRow());
}

export function freezeFirstColumn(): boolean {
  return dismissClipboardOverlayIfChanged(session.freezeFirstColumn());
}

export function freezePanesAtActiveCell(): boolean {
  return dismissClipboardOverlayIfChanged(session.freezePanesAtActiveCell());
}

export function unfreezePanes(): boolean {
  return dismissClipboardOverlayIfChanged(session.unfreezePanes());
}
