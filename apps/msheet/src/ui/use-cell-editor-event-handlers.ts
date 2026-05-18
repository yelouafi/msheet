import { useCallback, type KeyboardEvent as ReactKeyboardEvent } from "react";
import type { EditorKeyboardActions } from "../store/editor-keyboard-model";

interface UseCellEditorEventHandlersOptions {
  commitEdit: () => void;
  keyboardActions: EditorKeyboardActions;
  onEditorBlur: () => void;
  onHandledEditorKey: () => void;
  onUnhandledEditorKey: () => void;
}

export function useCellEditorEventHandlers({
  commitEdit,
  keyboardActions,
  onEditorBlur,
  onHandledEditorKey,
  onUnhandledEditorKey,
}: UseCellEditorEventHandlersOptions): {
  onBlur: () => void;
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
    }, "cell")) {
      onHandledEditorKey();
      event.preventDefault();
      event.stopPropagation();
      return;
    }

    onUnhandledEditorKey();
  }, [keyboardActions, onHandledEditorKey, onUnhandledEditorKey]);

  const onBlur = useCallback(() => {
    onEditorBlur();
    setTimeout(() => {
      if (!keyboardActions.shouldCommitCellEditorBlur()) return;
      commitEdit();
    }, 150);
  }, [commitEdit, keyboardActions, onEditorBlur]);

  return { onBlur, onKeyDown };
}
