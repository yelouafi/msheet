import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

interface UseFormulaBarKeyboardHandlersOptions {
  onHandledEditorKey: () => void;
  onUnhandledEditorKey: () => void;
}

export function useFormulaBarKeyboardHandlers({
  onHandledEditorKey,
  onUnhandledEditorKey,
}: UseFormulaBarKeyboardHandlersOptions): {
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
    }, "formulaBar")) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [onHandledEditorKey, onUnhandledEditorKey]);

  return { onKeyDown };
}
