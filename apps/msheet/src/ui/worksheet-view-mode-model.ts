import {
  loadPersistedWorksheetViewMode,
  savePersistedWorksheetViewMode,
  type WorksheetViewMode,
} from "../store/display-language-persistence";

type WorksheetViewModeListener = (mode: WorksheetViewMode) => void;

let worksheetViewModeSetting = loadPersistedWorksheetViewMode();
const listeners = new Set<WorksheetViewModeListener>();

function notifyWorksheetViewModeListeners(): void {
  for (const listener of listeners) listener(worksheetViewModeSetting);
}

export function getWorksheetViewMode(): WorksheetViewMode {
  return worksheetViewModeSetting;
}

export function resetWorksheetViewMode(mode?: WorksheetViewMode): WorksheetViewMode {
  worksheetViewModeSetting = mode ?? loadPersistedWorksheetViewMode();
  notifyWorksheetViewModeListeners();
  return worksheetViewModeSetting;
}

export function setWorksheetViewMode(mode: WorksheetViewMode): void {
  worksheetViewModeSetting = mode;
  savePersistedWorksheetViewMode(mode);
  notifyWorksheetViewModeListeners();
}

export function subscribeWorksheetViewMode(
  listener: WorksheetViewModeListener,
): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

export type { WorksheetViewMode };
