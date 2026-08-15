import {
  loadPersistedShowHeadings,
  savePersistedShowHeadings,
} from "../store/display-language-persistence";

type ShowHeadingsListener = (showHeadings: boolean) => void;

let showHeadingsSetting = loadPersistedShowHeadings();
const listeners = new Set<ShowHeadingsListener>();

function notifyShowHeadingsListeners(): void {
  for (const listener of listeners) {
    listener(showHeadingsSetting);
  }
}

export function getShowHeadings(): boolean {
  return showHeadingsSetting;
}

export function resetShowHeadings(showHeadings?: boolean): boolean {
  showHeadingsSetting = showHeadings ?? loadPersistedShowHeadings();
  notifyShowHeadingsListeners();
  return showHeadingsSetting;
}

export function setShowHeadings(showHeadings: boolean): void {
  showHeadingsSetting = showHeadings;
  savePersistedShowHeadings(showHeadingsSetting);
  notifyShowHeadingsListeners();
}

export function subscribeShowHeadings(
  listener: ShowHeadingsListener,
): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
