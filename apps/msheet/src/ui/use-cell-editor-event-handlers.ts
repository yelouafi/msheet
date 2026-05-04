import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface UseCellEditorEventHandlersOptions {
  commitEdit: () => void;
  onEditorBlur: () => void;
  onHandledEditorKey: () => void;
  onUnhandledEditorKey: () => void;
}

export function useCellEditorEventHandlers({
  commitEdit,
  onEditorBlur,
  onHandledEditorKey,
  onUnhandledEditorKey,
}: UseCellEditorEventHandlersOptions): {
  onBlur: () => void;
  onKeyDown: (event: ReactKeyboardEvent<HTMLTextAreaElement>) => void;
} {
  const onKeyDown = useCallback((event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    const store = useSpreadsheetStore.getState();
    if (store.handleFormulaAutocompleteKey({ key: event.key })) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (store.handleEditorKey({
      key: event.key,
      shift: event.shiftKey,
      meta: event.metaKey,
      ctrl: event.ctrlKey,
      alt: event.altKey,
    }, "cell")) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [onHandledEditorKey, onUnhandledEditorKey]);

  const onBlur = useCallback(() => {
    onEditorBlur();
    setTimeout(() => {
      const store = useSpreadsheetStore.getState();
      if (!store.editingCell) return;
      if (store.isFormulaMode()) return;
      commitEdit();
    }, 150);
  }, [commitEdit, onEditorBlur]);

  return { onBlur, onKeyDown };
}
