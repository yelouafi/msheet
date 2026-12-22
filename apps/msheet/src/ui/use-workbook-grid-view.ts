import type {WorkbookSessionSnapshot} from "./spreadsheet-ui-session";
import {useEffect, useLayoutEffect, useRef, useState, useSyncExternalStore} from "react";
import {createWorkbookGridView} from "./spreadsheet-ui-renderer";
import {loadPersistedUiSettings, updatePersistedUiSettings} from "../store/display-language-persistence";

/** Browser preference persistence; renderer owns the actual grid view settings. */
export function useWorkbookGridView(onError: (error: unknown) => void, session: WorkbookSessionSnapshot, workbookId?: string) {
  const splitKey = workbookId ? `msheet-split-pane-preferences:${workbookId}` : "msheet-split-pane-preferences";
  const [initial] = useState(loadPersistedUiSettings);
  // The menu row is app chrome: it never reaches the renderer's options.
  const {showMenus: initialShowMenus, ...gridInitial} = initial;
  const errors = useRef(onError); errors.current = onError;
  const [view] = useState(() => {
    let splitPreferences;
    try {const saved = JSON.parse(localStorage.getItem(splitKey) ?? "{}");
      if (saved && typeof saved === "object" && !Array.isArray(saved)) splitPreferences = saved;
    } catch { /* Unreadable browser preferences use defaults. */ }
    const view = createWorkbookGridView({...gridInitial, splitPreferences}, error => errors.current(error));
    view.reconcile(session); return view;
  });
  useLayoutEffect(() => {view.reconcile(session);}, [view, session]);
  const model = useSyncExternalStore(view.subscribe, view.snapshot);
  const [showFormulaBar, setShowFormulaBar] = useState(initial.showFormulaBar ?? true);
  const [showMenus, setShowMenus] = useState(initialShowMenus ?? true);
  useEffect(() => {updatePersistedUiSettings({worksheetViewMode: model.worksheetViewMode, showFormulaBar, showMenus, showFormulas: model.showFormulas, showHeadings: model.showHeadings});},
    [showFormulaBar, showMenus, model.showFormulas, model.showHeadings, model.worksheetViewMode]);
  useEffect(() => {try {localStorage.setItem(splitKey, JSON.stringify(model.splitPreferences));} catch { /* Keep transient view state if storage is unavailable. */ }}, [model.splitPreferences, splitKey]);
  return {view, model, showFormulaBar, setShowFormulaBar, showMenus, setShowMenus};
}
