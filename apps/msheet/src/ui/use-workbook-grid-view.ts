import type {WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import {useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {createWorkbookGridView} from "./spreadsheet-ui-renderer";
import {loadPersistedUiSettings, updatePersistedUiSettings} from "../store/display-language-persistence";

/** Browser preference persistence; renderer owns the actual grid view settings. */
export function useWorkbookGridView(onError: (error: unknown) => void, session: WorkbookSessionSnapshot, workbookId?: string) {
  const splitKey = workbookId ? `msheet-split-pane-preferences:${workbookId}` : "msheet-split-pane-preferences";
  const [initial] = useState(loadPersistedUiSettings);
  const errors = useRef(onError); errors.current = onError;
  const [view] = useState(() => {
    let splitPreferences;
    try {const saved = JSON.parse(localStorage.getItem(splitKey) ?? "{}");
      if (saved && typeof saved === "object" && !Array.isArray(saved)) splitPreferences = saved;
    } catch { /* Unreadable browser preferences use defaults. */ }
    const view = createWorkbookGridView({...initial, splitPreferences}, error => errors.current(error));
    view.reconcile(session); return view;
  });
  useLayoutEffect(() => {view.reconcile(session);}, [view, session]);
  const model = useSyncExternalStore(view.subscribe, view.snapshot);
  const [showFormulaBar, setShowFormulaBar] = useState(initial.showFormulaBar ?? true);
  useEffect(() => {updatePersistedUiSettings({worksheetViewMode: model.worksheetViewMode, showFormulaBar, showFormulas: model.showFormulas, showHeadings: model.showHeadings});},
    [showFormulaBar, model.showFormulas, model.showHeadings, model.worksheetViewMode]);
  useEffect(() => {try {localStorage.setItem(splitKey, JSON.stringify(model.splitPreferences));} catch { /* Keep transient view state if storage is unavailable. */ }}, [model.splitPreferences, splitKey]);
  return {view, model, showFormulaBar, setShowFormulaBar};
}
