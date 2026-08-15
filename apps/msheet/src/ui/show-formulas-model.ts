import {
  loadPersistedShowFormulas,
  savePersistedShowFormulas,
} from "../store/display-language-persistence";

type ShowFormulasListener = (showFormulas: boolean) => void;

let showFormulasSetting = loadPersistedShowFormulas();
const listeners = new Set<ShowFormulasListener>();

function notifyShowFormulasListeners(): void {
  for (const listener of listeners) {
    listener(showFormulasSetting);
  }
}

export function getShowFormulas(): boolean {
  return showFormulasSetting;
}

export function resetShowFormulas(showFormulas?: boolean): boolean {
  showFormulasSetting = showFormulas ?? loadPersistedShowFormulas();
  notifyShowFormulasListeners();
  return showFormulasSetting;
}

export function setShowFormulas(showFormulas: boolean): void {
  showFormulasSetting = showFormulas;
  savePersistedShowFormulas(showFormulasSetting);
  notifyShowFormulasListeners();
}

export function subscribeShowFormulas(
  listener: ShowFormulasListener,
): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}
