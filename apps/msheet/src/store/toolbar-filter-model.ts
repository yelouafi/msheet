import { session } from "./spreadsheet-runtime";

function dismissClipboardOverlayIfChanged(changed: boolean): boolean {
  if (changed) {
    session.dismissClipboardOverlay();
  }
  return changed;
}

export function canCreateRangeFilter(): boolean {
  return session.canCreateRangeFilter();
}

export function createRangeFilterFromSelection(): boolean {
  return dismissClipboardOverlayIfChanged(session.createRangeFilterFromSelection());
}

export function canClearRangeFilters(): boolean {
  return session.canClearRangeFilters();
}

export function clearRangeFilters(): boolean {
  return dismissClipboardOverlayIfChanged(session.clearRangeFilters());
}
