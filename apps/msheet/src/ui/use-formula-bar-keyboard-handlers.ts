import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import { useEditorKeyboardStoreBridge } from "./use-editor-keyboard-store-bridge";

interface UseFormulaBarKeyboardHandlersOptions {
  onHandledEditorKey: () => void;
  onReturnFocusToGrid: () => void;
  onUnhandledEditorKey: () => void;
}

export function useFormulaBarKeyboardHandlers({
  onHandledEditorKey,
  onReturnFocusToGrid,
  onUnhandledEditorKey,
}: UseFormulaBarKeyboardHandlersOptions): {
  onKeyDown: (event: ReactKeyboardEvent<HTMLTextAreaElement>) => void;
} {
  const editorKeyboard = useEditorKeyboardStoreBridge();

  const onKeyDown = useCallback((event: ReactKeyboardEvent<HTMLTextAreaElement>) => {
    if (editorKeyboard.handleFormulaAssistKey(event.key)) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    if (editorKeyboard.handleEditorKey({
      key: event.key,
      shift: event.shiftKey,
      meta: event.metaKey,
      ctrl: event.ctrlKey,
      alt: event.altKey,
    }, "formulaBar")) {
      onHandledEditorKey();
      if (
        event.key === "Escape"
        || (
          event.key === "Enter"
          && !event.altKey
          && !event.ctrlKey
          && !event.metaKey
        )
      ) {
        onReturnFocusToGrid();
      }
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [editorKeyboard, onHandledEditorKey, onReturnFocusToGrid, onUnhandledEditorKey]);

  return { onKeyDown };
}
