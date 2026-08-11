import {
  loadPersistedShowFormulaBar,
  savePersistedShowFormulaBar,
} from "../store/display-language-persistence";

type ShowFormulaBarListener = (showFormulaBar: boolean) => void;

let showFormulaBarSetting = loadPersistedShowFormulaBar();
const listeners = new Set<ShowFormulaBarListener>();

function notifyShowFormulaBarListeners(): void {
  for (const listener of listeners) {
    listener(showFormulaBarSetting);
  }
}

export function getShowFormulaBar(): boolean {
  return showFormulaBarSetting;
}

export function resetShowFormulaBar(showFormulaBar?: boolean): boolean {
  showFormulaBarSetting = showFormulaBar ?? loadPersistedShowFormulaBar();
  notifyShowFormulaBarListeners();
  return showFormulaBarSetting;
}

export function setShowFormulaBar(showFormulaBar: boolean): void {
  showFormulaBarSetting = showFormulaBar;
  savePersistedShowFormulaBar(showFormulaBarSetting);
  notifyShowFormulaBarListeners();
}

export function subscribeShowFormulaBar(
  listener: ShowFormulaBarListener,
): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
