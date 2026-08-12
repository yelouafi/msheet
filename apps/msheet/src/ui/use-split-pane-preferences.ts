import { useCallback, useEffect, useSyncExternalStore } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";
import {
  getSplitPanePreference,
  setSplitPaneAxisRatio,
  setSplitPanePreference,
  subscribeSplitPanePreferences,
} from "./split-pane-preferences-model";
import { useGridFocusReturn } from "./use-grid-focus-return";
import type { GridSplitPanePreference } from "./spreadsheet-ui-renderer";

function getActiveSheetSplitContext(): string {
  const session = getSpreadsheetSessionRuntimeBinding().session;
  const sheetId = session.getState().activeSheetId;
  const sheet = session.grid.getDocumentState().sheets[sheetId];
  return `${sheetId}\u0000${sheet?.frozenRows ?? 0}\u0000${sheet?.frozenColumns ?? 0}`;
}

export function useSplitPanePreferences() {
  const returnFocusToGrid = useGridFocusReturn();
  const context = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getActiveSheetSplitContext,
  );
  const [sheetId, frozenRows = "0", frozenColumns = "0"] = context.split("\u0000");
  const preference = useSyncExternalStore(
    subscribeSplitPanePreferences,
    () => getSplitPanePreference(sheetId),
    () => getSplitPanePreference(sheetId),
  );
  const hasFrozenPanes = Number(frozenRows) > 0 || Number(frozenColumns) > 0;

  useEffect(() => {
    if (hasFrozenPanes && (
      preference.horizontalRatio !== null
      || preference.verticalRatio !== null
    )) {
      setSplitPanePreference(sheetId, null);
    }
  }, [hasFrozenPanes, preference, sheetId]);

  const applyPreference = useCallback((next: GridSplitPanePreference) => {
    const { interaction, session } = getSpreadsheetSessionRuntimeBinding();
    if (next.horizontalRatio !== null || next.verticalRatio !== null) {
      session.toolbar.unfreezePanes();
    }
    setSplitPanePreference(sheetId, next);
    const state = session.getState();
    if (!state.editingCell) {
      returnFocusToGrid();
      return;
    }
    interaction.focusEditor(state.editorSelectionStart, state.editorSelectionEnd);
    queueMicrotask(() => requestAnimationFrame(() => {
      const editor = document.querySelector<HTMLTextAreaElement>(
        'textarea[aria-label="Cell editor"]',
      );
      editor?.focus();
      editor?.setSelectionRange(state.editorSelectionStart, state.editorSelectionEnd);
    }));
  }, [returnFocusToGrid, sheetId]);

  const applyAxisRatio = useCallback((
    axis: "horizontal" | "vertical",
    ratio: number | null,
  ) => {
    setSplitPaneAxisRatio(sheetId, axis, ratio);
  }, [sheetId]);

  return {
    applyAxisRatio,
    applyPreference,
    hasFrozenPanes,
    preference,
    sheetId,
  };
}
