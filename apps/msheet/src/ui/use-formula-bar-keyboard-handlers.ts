import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import type { EditorKeyboardActions } from "./spreadsheet-editor-actions";

interface UseFormulaBarKeyboardHandlersOptions {
  keyboardActions: EditorKeyboardActions;
  onHandledEditorKey: () => void;
  onReturnFocusToGrid: (restoreFrom?: HTMLElement | null) => void;
  onUnhandledEditorKey: () => void;
}

export function useFormulaBarKeyboardHandlers({
  keyboardActions,
  onHandledEditorKey,
  onReturnFocusToGrid,
  onUnhandledEditorKey,
}: UseFormulaBarKeyboardHandlersOptions): {
  onKeyDown: (event: ReactKeyboardEvent<HTMLTextAreaElement>) => void;
} {
  const onKeyDown = useCallback((event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (keyboardActions.handleFormulaAssistKey(event.key)) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (keyboardActions.handleEditorKey({
      key: event.key,
      shift: event.shiftKey,
      meta: event.metaKey,
      ctrl: event.ctrlKey,
      alt: event.altKey,
    }, "formulaBar")) {
      onHandledEditorKey();
      const commitRejected = keyboardActions.isEditingCell();
      if (
        !commitRejected
        && (
          event.key === "Escape"
          || (
            event.key === "Enter"
            && !event.altKey
            && !event.ctrlKey
            && !event.metaKey
          )
        )
      ) {
        onReturnFocusToGrid(event.currentTarget);
      }
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [keyboardActions, onHandledEditorKey, onReturnFocusToGrid, onUnhandledEditorKey]);

  return { onKeyDown };
}
